import streamlit as st
from docx import Document
from openai import OpenAI
import anthropic as anthropic_sdk
from dotenv import load_dotenv, set_key
import os, io, json, re, zipfile, difflib, unicodedata
from html import escape as _he
from lxml import etree
from copy import deepcopy
from datetime import datetime

ENV_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".env")
load_dotenv(ENV_PATH)

W   = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML = "http://www.w3.org/XML/1998/namespace"
WQ  = f"{{{W}}}"

AUTHOR        = ""
COLOR_DEL     = "FF0000"
COLOR_INS     = "70AD47"
COLOR_COMMENT = "2E75B6"

PROVIDERS = {
    "DeepSeek": {
        "models":   ["deepseek-v4-flash", "deepseek-v4-pro", "deepseek-chat", "deepseek-reasoner"],
        "base_url": "https://api.deepseek.com",
        "env_key":  "DEEPSEEK_API_KEY",
        "key_hint": "sk-...",
    },
    "Claude (Anthropic)": {
        "models":   ["claude-sonnet-4-6", "claude-haiku-4-5-20251001", "claude-opus-4-8"],
        "base_url": None,
        "env_key":  "ANTHROPIC_API_KEY",
        "key_hint": "sk-ant-...",
    },
    "Qwen (通义千问)": {
        "models":   ["qwen3.7-plus", "qwen-max", "qwen-plus"],
        "base_url": "https://dashscope.aliyuncs.com/compatible-mode/v1",
        "env_key":  "QWEN_API_KEY",
        "key_hint": "sk-...",
    },
}

# ─── 系统 Prompt（代码层固定，用户不可见）────────────────────────────────────
# 负责：JSON 格式约束 + original 铁律
SYSTEM_MSG = """你只能输出一个合法的 JSON 对象，不要任何其他文字，不要 markdown 代码块，不要解释。

JSON 结构（字段名不可更改）：
{"scores":{"task_response":6.0,"coherence_cohesion":6.0,"lexical_resource":6.0,"grammar":6.0,"overall":6.0},"overall_comment":"总体评价2-3句","annotations":[{"original":"原文精确复制","liang_dian":"此句亮点说明，无亮点则留空字符串","ti_sheng":"此句问题描述，无问题则留空字符串","correction":"修改后句子，无需修改则与original完全相同","alternatives":["替换词或替换表达1","替换词或替换表达2"]}],"writing_tips":["建议1","建议2"]}

字段填写规则：
- liang_dian 和 ti_sheng 相互独立，可以同时非空（既有亮点又有问题时两个都填）
- correction：有语法/词汇错误时给出修改版本；无错误时与 original 完全相同
- alternatives：针对句中某个词或表达，给出 1-3 个更好的替换，无建议时给空数组

original 字段铁律（违反则整条批注作废）：
1. 必须与原文一字不差：大小写、标点、空格、拼写错误全部原样保留，不能修正
2. 必须是完整句子（以句号/问号/感叹号结尾），不能截取片段
3. 无法确认精确写法时，跳过该句，选其他句子"""

# ─── 用户可编辑 Prompt（只写批改逻辑）────────────────────────────────────────
DEFAULT_PROMPT = """# Role
你是一位有10年经验的雅思写作考官，熟悉剑桥官方评分标准，批改风格严格但具建设性。

# Skills — 评分维度
按以下4个维度独立评分（0-9分，0.5为单位）：
- Task Response/Achievement：论点是否切题、立场是否清晰、论证是否充分
- Coherence & Cohesion：段落结构、逻辑衔接、连接词使用是否恰当
- Lexical Resource：词汇多样性、准确性、搭配是否地道
- Grammatical Range & Accuracy：句式多样性、语法错误的频率与严重程度

# Workflow
第一步：通读全文，判断作文类型（Task 1 图表描述 / Task 2 议论文）和整体水平。
第二步：找出 4-6 个值得标注的句子，对每句独立判断并填写以下字段：
  - liang_dian：该句有亮点（高级句式、精准词汇、有力论证等）时填写；无亮点留空
  - ti_sheng：该句有语法/词汇/逻辑问题时，具体描述问题；无问题留空
  - correction：有问题时给出修改后的完整句子；无需修改时与原句完全相同
  - alternatives：针对句中某个具体词或表达，推荐 1-3 个更地道的替换；无建议则留空数组
  注意：liang_dian 和 ti_sheng 完全独立，一句话可以同时有亮点和问题，两个字段都填。
第三步：按4个维度独立打分，overall 取四项均值（保留0.5精度）。
第四步：写2-3句总体评价，再给出2条针对本文最重要的提升建议。

# 注意事项
- 批注宁少勿多，每条必须有实质内容，不要为凑数而标注
- 问题描述要具体（"主谓不一致" 优于 "语法有误"）
- correction 只改错误部分，保持作者原意，不要大幅改写

作文：
{essay_text}"""


class Counter:
    def __init__(self, start=100):
        self.n = start
    def next(self):
        v = self.n; self.n += 1; return v


def _t(parent, text):
    t = etree.SubElement(parent, f"{WQ}t")
    t.text = text
    t.set(f"{{{XML}}}space", "preserve")

def _make_plain_run(text, base_rpr=None):
    r = etree.Element(f"{WQ}r")
    if base_rpr is not None:
        r.insert(0, deepcopy(base_rpr))
    _t(r, text)
    return r

def _make_strike_run(text, rev_id, date_str, base_rpr=None):
    r = etree.Element(f"{WQ}r")
    rPr = etree.Element(f"{WQ}rPr")
    if base_rpr is not None:
        for child in base_rpr:
            rPr.append(deepcopy(child))
    c = etree.SubElement(rPr, f"{WQ}color")
    c.set(f"{WQ}val", COLOR_DEL)
    etree.SubElement(rPr, f"{WQ}strike")
    rPrChange = etree.SubElement(rPr, f"{WQ}rPrChange")
    rPrChange.set(f"{WQ}id", str(rev_id))
    rPrChange.set(f"{WQ}author", AUTHOR)
    rPrChange.set(f"{WQ}date", date_str)
    orig_rpr = etree.SubElement(rPrChange, f"{WQ}rPr")
    if base_rpr is not None:
        for child in base_rpr:
            orig_rpr.append(deepcopy(child))
    r.insert(0, rPr)
    _t(r, text)
    return r

def _make_ins_element(text, ins_id, date_str, base_rpr=None):
    ins = etree.Element(f"{WQ}ins")
    ins.set(f"{WQ}id", str(ins_id))
    ins.set(f"{WQ}author", AUTHOR)
    ins.set(f"{WQ}date", date_str)
    r = etree.SubElement(ins, f"{WQ}r")
    rPr = etree.Element(f"{WQ}rPr")
    if base_rpr is not None:
        for child in base_rpr:
            rPr.append(deepcopy(child))
    c = etree.SubElement(rPr, f"{WQ}color")
    c.set(f"{WQ}val", COLOR_INS)
    r.insert(0, rPr)
    _t(r, text)
    return ins

def _make_colored_para(text, color=COLOR_COMMENT):
    p = etree.Element(f"{WQ}p")
    r = etree.SubElement(p, f"{WQ}r")
    rPr = etree.SubElement(r, f"{WQ}rPr")
    c = etree.SubElement(rPr, f"{WQ}color")
    c.set(f"{WQ}val", color)
    _t(r, text)
    return p

def _diff_elements(original, correction, counter, date_str, base_rpr=None):
    orig_tok = re.findall(r'\S+|\s+', original)
    corr_tok = re.findall(r'\S+|\s+', correction)
    sm = difflib.SequenceMatcher(None, orig_tok, corr_tok, autojunk=False)
    els = []
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == 'equal':
            els.append(_make_plain_run("".join(orig_tok[i1:i2]), base_rpr))
        elif op in ('delete', 'replace'):
            els.append(_make_strike_run("".join(orig_tok[i1:i2]), counter.next(), date_str, base_rpr))
            if op == 'replace':
                els.append(_make_ins_element("".join(corr_tok[j1:j2]), counter.next(), date_str, base_rpr))
        elif op == 'insert':
            els.append(_make_ins_element("".join(corr_tok[j1:j2]), counter.next(), date_str, base_rpr))
    return els


def _norm(s):
    s = unicodedata.normalize("NFKC", s)
    s = re.sub(r"[''']", "'", s)
    s = re.sub(r'["""]', '"', s)
    s = re.sub(r"\s+", " ", s).strip()
    return s

def _fuzzy_find(text, query, threshold=0.82):
    idx = text.find(query)
    if idx != -1:
        return idx, query
    norm_text  = _norm(text)
    norm_query = _norm(query)
    idx = norm_text.find(norm_query)
    if idx != -1:
        words = query.split()
        if words:
            start = text.find(words[0])
            if start != -1:
                end = text.find(words[-1], start + max(len(words[0]), 1))
                if end != -1:
                    return start, text[start: end + len(words[-1])]
    word_spans = [(m.start(), m.end(), m.group()) for m in re.finditer(r"\S+", text)]
    query_words = query.split()
    n = len(query_words)
    if n == 0 or len(word_spans) < n:
        return None
    best_ratio, best_i = 0.0, -1
    for i in range(len(word_spans) - n + 1):
        window = [ws[2] for ws in word_spans[i: i + n]]
        ratio  = difflib.SequenceMatcher(None, query_words, window, autojunk=False).ratio()
        if ratio > best_ratio:
            best_ratio, best_i = ratio, i
    if best_ratio >= threshold and best_i >= 0:
        start = word_spans[best_i][0]
        end   = word_spans[best_i + n - 1][1]
        return start, text[start:end]
    return None


def _para_text(para_el):
    return "".join((r.findtext(f"{WQ}t") or "") for r in para_el.findall(f"{WQ}r"))

def _annotate_para(para_el, original, correction, counter, date_str):
    full  = _para_text(para_el)
    match = _fuzzy_find(full, original)
    runs  = para_el.findall(f"{WQ}r")
    if match is None or not runs:
        return False
    idx, matched = match
    if matched != original and correction == original:
        correction = matched
    base_rpr = None
    rpr0 = runs[0].find(f"{WQ}rPr")
    if rpr0 is not None:
        base_rpr = deepcopy(rpr0)
    ppr = para_el.find(f"{WQ}pPr")
    pos = (list(para_el).index(ppr) + 1) if ppr is not None else 0
    for r in runs:
        para_el.remove(r)
    before = full[:idx]
    after  = full[idx + len(matched):]

    def ins(el):
        nonlocal pos
        para_el.insert(pos, el)
        pos += 1

    if before:
        ins(_make_plain_run(before, base_rpr))
    if correction and correction != matched:
        for el in _diff_elements(matched, correction, counter, date_str, base_rpr):
            ins(el)
    else:
        ins(_make_plain_run(matched, base_rpr))
    if after:
        ins(_make_plain_run(after, base_rpr))
    return True


def test_api(provider, model, api_key):
    try:
        if provider == "Claude (Anthropic)":
            ac = anthropic_sdk.Anthropic(api_key=api_key, timeout=10.0)
            msg = ac.messages.create(
                model=model, max_tokens=20,
                messages=[{"role": "user", "content": "Reply with OK only."}]
            )
            return f"连接成功！模型回复：{msg.content[0].text.strip()}"
        else:
            oc = OpenAI(api_key=api_key, base_url=PROVIDERS[provider]["base_url"], timeout=10.0)
            resp = oc.chat.completions.create(
                model=model, max_tokens=20,
                messages=[{"role": "user", "content": "Reply with OK only."}]
            )
            return f"连接成功！模型回复：{resp.choices[0].message.content.strip()}"
    except Exception as e:
        msg = str(e)
        if "timed out" in msg or "timeout" in msg.lower():
            return "连接超时：网络无法访问该 API（国内访问 Anthropic 需要挂 VPN）"
        return f"连接失败：{msg}"


GRADE_TIMEOUT      = 90
MAX_RETRIES        = 2
DEFAULT_MAX_TOKENS = 1200

def _call_api(provider, model, api_key, system_msg, user_msg, max_tokens=DEFAULT_MAX_TOKENS):
    if provider == "Claude (Anthropic)":
        ac = anthropic_sdk.Anthropic(api_key=api_key, timeout=GRADE_TIMEOUT)
        msg = ac.messages.create(
            model=model, max_tokens=max_tokens,
            system=system_msg,
            messages=[{"role": "user", "content": user_msg}]
        )
        return msg.content[0].text.strip()
    else:
        oc = OpenAI(api_key=api_key,
                    base_url=PROVIDERS[provider]["base_url"],
                    timeout=GRADE_TIMEOUT)
        resp = oc.chat.completions.create(
            model=model,
            messages=[{"role": "system", "content": system_msg},
                      {"role": "user",   "content": user_msg}],
            temperature=0.2,
            max_tokens=max_tokens,
        )
        return resp.choices[0].message.content.strip()

def grade_essay(essay_text, prompt_template, provider, model, api_key, max_tokens=DEFAULT_MAX_TOKENS):
    if "{essay_text}" not in prompt_template:
        raise ValueError("Prompt 中缺少 {essay_text} 占位符")
    user_msg = prompt_template.replace("{essay_text}", essay_text)

    last_err = None
    raw = ""
    for attempt in range(1, MAX_RETRIES + 1):
        try:
            raw = _call_api(provider, model, api_key, SYSTEM_MSG, user_msg, max_tokens=max_tokens)
            # 清洗：去掉 JSON 前后一切杂质（AI 可能在 JSON 前后加解释文字）
            raw = re.sub(r'^[^{\[]*', '', raw, flags=re.DOTALL)
            raw = re.sub(r'[^}\]]*$', '', raw, flags=re.DOTALL)
            return json.loads(raw)
        except Exception as e:
            last_err = e
            is_timeout  = any(k in str(e).lower() for k in ("timeout", "timed out", "read timeout"))
            is_json_err = isinstance(e, json.JSONDecodeError)
            if (is_timeout or is_json_err) and attempt < MAX_RETRIES:
                continue   # 超时或 JSON 格式错误都重试
            break

    # 所有重试失败后给出有用的错误信息
    if isinstance(last_err, json.JSONDecodeError):
        snippet = raw[:300] if raw else "(空回复)"
        raise ValueError(f"AI 返回格式有误（已重试 {MAX_RETRIES} 次）。\n原始回复片段：\n{snippet}")
    raise last_err


def build_annotated_docx(file_bytes, feedback, author=""):
    global AUTHOR
    AUTHOR = author
    with zipfile.ZipFile(io.BytesIO(file_bytes)) as zin:
        files = {name: zin.read(name) for name in zin.namelist()}
    doc_el = etree.fromstring(files["word/document.xml"])
    body         = doc_el.find(f"{WQ}body")
    direct_paras = [el for el in body if el.tag == f"{WQ}p"]
    date_str     = datetime.utcnow().strftime("%Y-%m-%dT%H:%M:%SZ")
    counter      = Counter(start=100)
    insertions   = []
    for ann in feedback.get("annotations", []):
        original     = ann.get("original",   "").strip()
        correction   = ann.get("correction", original).strip()
        liang_dian   = ann.get("liang_dian", "").strip()
        ti_sheng     = ann.get("ti_sheng",   "").strip()
        alternatives = ann.get("alternatives", [])
        if len(original) < 5:
            continue
        for para_el in direct_paras:
            if _fuzzy_find(_para_text(para_el), original) is not None:
                ok = _annotate_para(para_el, original, correction, counter, date_str)
                if ok:
                    new_paras = []
                    if liang_dian:
                        new_paras.append(_make_colored_para(f"亮点: {liang_dian}"))
                    if ti_sheng:
                        new_paras.append(_make_colored_para(f"提升: {ti_sheng}"))
                    for alt in alternatives:
                        new_paras.append(_make_colored_para(f"• {alt}"))
                    if new_paras:
                        insertions.append((list(body).index(para_el), new_paras))
                break
    for body_idx, new_paras in sorted(insertions, key=lambda x: x[0], reverse=True):
        for i, p in enumerate(new_paras):
            body.insert(body_idx + 1 + i, p)
    files["word/document.xml"] = etree.tostring(
        doc_el, xml_declaration=True, encoding="UTF-8", standalone=True
    )
    files.pop("word/comments.xml", None)
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in files.items():
            zout.writestr(name, data)
    return buf.getvalue()


def _diff_html(original, correction):
    orig_tok = re.findall(r'\S+|\s+', original)
    corr_tok = re.findall(r'\S+|\s+', correction)
    sm  = difflib.SequenceMatcher(None, orig_tok, corr_tok, autojunk=False)
    out = ""
    for op, i1, i2, j1, j2 in sm.get_opcodes():
        if op == "equal":
            out += _he("".join(orig_tok[i1:i2]))
        elif op in ("delete", "replace"):
            out += (f'<span style="color:#C00000;text-decoration:line-through;">'
                    f'{_he("".join(orig_tok[i1:i2]))}</span>')
            if op == "replace":
                out += (f'<span style="color:#375623;text-decoration:underline;'
                        f'text-underline-offset:2px;">'
                        f'{_he("".join(corr_tok[j1:j2]))}</span>')
        elif op == "insert":
            out += (f'<span style="color:#375623;text-decoration:underline;'
                    f'text-underline-offset:2px;">'
                    f'{_he("".join(corr_tok[j1:j2]))}</span>')
    return out

def build_html_preview(essay_text, feedback):
    ann_map = {}
    for ann in feedback.get("annotations", []):
        orig = ann.get("original", "").strip()
        if orig and orig not in ann_map:
            ann_map[orig] = ann
    paragraphs = [p for p in essay_text.split("\n") if p.strip()]
    parts = ['<div style="font-family:Georgia,serif;font-size:15px;line-height:1.9;color:#1a1a1a;">']
    for para in paragraphs:
        found = []
        for orig, ann in ann_map.items():
            result = _fuzzy_find(para, orig)
            if result is not None:
                idx, matched = result
                found.append((idx, matched, ann))
        found.sort(key=lambda x: x[0])
        block = '<div style="margin-bottom:18px;">'
        pos   = 0
        for idx, matched, ann in found:
            if idx > pos:
                block += _he(para[pos:idx])
            orig_key     = ann.get("original", matched).strip()
            correction   = ann.get("correction", orig_key).strip()
            liang_dian   = ann.get("liang_dian", "").strip()
            ti_sheng     = ann.get("ti_sheng",   "").strip()
            alternatives = ann.get("alternatives", [])
            has_change   = correction and correction != matched and correction != orig_key
            bg    = "#FFF3CD" if (has_change or ti_sheng) else "#D4EDDA"
            inner = _diff_html(matched, correction) if has_change else _he(matched)
            block += (f'<span style="background:{bg};padding:1px 3px;border-radius:3px;">'
                      f'{inner}</span>')
            if liang_dian or ti_sheng or alternatives:
                lines = []
                if liang_dian:
                    lines.append(f"亮点: {_he(liang_dian)}")
                if ti_sheng:
                    lines.append(f"提升: {_he(ti_sheng)}")
                if alternatives:
                    lines.append("替换词: " + " / ".join(_he(a) for a in alternatives))
                block += (
                    '<div style="background:#EBF3FB;color:#1F497D;'
                    'padding:5px 12px;margin:3px 0 6px 0;'
                    'border-left:3px solid #2E75B6;font-size:13px;'
                    'border-radius:0 4px 4px 0;line-height:1.6;">'
                    + "<br>".join(lines) + "</div>"
                )
            pos = idx + len(matched)
        if pos < len(para):
            block += _he(para[pos:])
        block += "</div>"
        parts.append(block)
    parts.append("</div>")
    return "".join(parts)


st.set_page_config(page_title="雅思作文批改工具", page_icon="📝", layout="wide")
st.title("📝 雅思作文批改工具")

def _load_key_for(provider_name):
    load_dotenv(ENV_PATH, override=True)
    return os.getenv(PROVIDERS[provider_name]["env_key"], "")

_defaults = {
    "feedback":      None,
    "annotated":     None,
    "out_name":      None,
    "custom_prompt": DEFAULT_PROMPT,
    "provider":      "DeepSeek",
    "model":         "deepseek-chat",
    "api_key":       _load_key_for("DeepSeek"),
    "author":        "",
    "max_tokens":    DEFAULT_MAX_TOKENS,
    "essay_text":    "",
}
for k, v in _defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

with st.sidebar:
    st.subheader("API 设置")
    provider = st.selectbox(
        "AI 供应商",
        list(PROVIDERS.keys()),
        index=list(PROVIDERS.keys()).index(st.session_state.provider),
    )
    if provider != st.session_state.provider:
        st.session_state.provider = provider
        st.session_state.model    = PROVIDERS[provider]["models"][0]
        st.session_state.api_key  = _load_key_for(provider)
    model_list = PROVIDERS[provider]["models"]
    model = st.selectbox(
        "模型",
        model_list,
        index=model_list.index(st.session_state.model) if st.session_state.model in model_list else 0,
    )
    st.session_state.model = model
    api_key = st.text_input(
        "API Key",
        value=st.session_state.api_key,
        type="password",
        placeholder=PROVIDERS[provider]["key_hint"],
        help="点击「保存 Key」可写入本地 .env，下次启动自动读取。"
    )
    st.session_state.api_key = api_key
    col_test, col_save = st.columns(2)
    with col_test:
        if st.button("测试连接", use_container_width=True):
            if not st.session_state.api_key:
                st.warning("请先填入 API Key")
            else:
                with st.spinner("测试中..."):
                    result = test_api(st.session_state.provider,
                                      st.session_state.model,
                                      st.session_state.api_key)
                if "连接成功" in result:
                    st.success(result)
                else:
                    st.error(result)
    with col_save:
        if st.button("保存 Key", use_container_width=True):
            if not st.session_state.api_key:
                st.warning("Key 为空")
            else:
                env_var = PROVIDERS[st.session_state.provider]["env_key"]
                set_key(ENV_PATH, env_var, st.session_state.api_key)
                st.success("已保存到 .env")
    st.session_state.author = st.text_input(
        "批注作者名（留空则不显示）",
        value=st.session_state.author,
        placeholder="例如：Miss Li",
    )
    st.session_state.max_tokens = st.number_input(
        "最大输出 Token 数",
        min_value=800,
        max_value=4000,
        value=st.session_state.max_tokens,
        step=100,
        help=f"雅思批改约需 900-1100 tokens。默认 {DEFAULT_MAX_TOKENS}，越小越快，太低可能截断。",
    )
    st.divider()
    st.subheader("批改指令")
    st.caption("JSON 输出格式由系统自动处理，这里只需写批改逻辑。{essay_text} 为作文占位符。")
    st.session_state.custom_prompt = st.text_area(
        "",
        value=st.session_state.custom_prompt,
        height=460,
    )
    if st.button("恢复默认指令"):
        st.session_state.custom_prompt = DEFAULT_PROMPT
        st.rerun()

PANEL_STYLE = (
    "overflow-y:auto;max-height:62vh;padding:14px 16px;"
    "border:1px solid #e0e0e0;border-radius:8px;background:#fafafa;"
)

uploaded_file = st.file_uploader("上传作文（.docx 格式）", type=["docx"])

if uploaded_file:
    file_bytes = uploaded_file.read()
    st.success(f"已上传：{uploaded_file.name}")
    essay_text = "\n\n".join(
        p.text for p in Document(io.BytesIO(file_bytes)).paragraphs if p.text.strip()
    )

    if st.button("开始批改", type="primary", use_container_width=True):
        if not st.session_state.api_key:
            st.error("请在左侧填入 API Key")
        else:
            with st.spinner(
                f"正在调用 {st.session_state.provider} · {st.session_state.model}"
                f"（超时或格式错误自动重试，最长 {GRADE_TIMEOUT * MAX_RETRIES} 秒）..."
            ):
                try:
                    feedback  = grade_essay(
                        essay_text,
                        st.session_state.custom_prompt,
                        st.session_state.provider,
                        st.session_state.model,
                        st.session_state.api_key,
                        max_tokens=st.session_state.max_tokens,
                    )
                    annotated = build_annotated_docx(
                        file_bytes, feedback, author=st.session_state.author
                    )
                    st.session_state.feedback   = feedback
                    st.session_state.annotated  = annotated
                    st.session_state.out_name   = uploaded_file.name.replace(".docx", "_批改.docx")
                    st.session_state.essay_text = essay_text
                except Exception as e:
                    st.error(f"批改失败：{e}")

    if st.session_state.feedback:
        fb          = st.session_state.feedback
        saved_essay = st.session_state.essay_text or essay_text

        st.divider()
        col_l, col_r = st.columns(2, gap="medium")

        with col_l:
            st.subheader("原文")
            orig_html = "".join(
                f'<p style="margin:0 0 14px 0;">{_he(p)}</p>'
                for p in saved_essay.split("\n") if p.strip()
            )
            st.markdown(
                f'<div style="{PANEL_STYLE}font-family:Georgia,serif;'
                f'font-size:15px;line-height:1.9;color:#1a1a1a;">{orig_html}</div>',
                unsafe_allow_html=True,
            )

        with col_r:
            st.subheader("批改预览")
            preview = build_html_preview(saved_essay, fb)
            st.markdown(
                f'<div style="{PANEL_STYLE}">{preview}</div>',
                unsafe_allow_html=True,
            )
            st.caption("黄底 = 有问题  绿底 = 仅亮点  红删除线 = 原文  绿下划线 = 修改建议")

        st.divider()
        scores = fb.get("scores", {})
        c1, c2, c3, c4, c5 = st.columns(5)
        c1.metric("Task Response",        scores.get("task_response", "-"))
        c2.metric("Coherence & Cohesion", scores.get("coherence_cohesion", "-"))
        c3.metric("Lexical Resource",     scores.get("lexical_resource", "-"))
        c4.metric("Grammar",              scores.get("grammar", "-"))
        c5.metric("Overall Band",         scores.get("overall", "-"))
        st.info(fb.get("overall_comment", ""))

        if fb.get("writing_tips"):
            st.subheader("写作建议")
            for tip in fb["writing_tips"]:
                st.markdown(f"- {tip}")

        st.divider()
        st.download_button(
            "下载批改后的 Word 文档",
            data=st.session_state.annotated,
            file_name=st.session_state.out_name,
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )
        st.caption("Word：审阅 → 显示标记。红色删除线 = 原文，绿色下划线 = 修改建议；蓝色段落 = 亮点/提升/替换词。")

else:
    st.session_state.feedback   = None
    st.session_state.annotated  = None
    st.session_state.out_name   = None
    st.session_state.essay_text = ""
    st.info("请上传 .docx 格式的雅思作文")
