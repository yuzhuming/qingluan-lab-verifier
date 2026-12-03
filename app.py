# -*- coding: utf-8 -*-
"""
实验数据核对器（Streamlit 单文件版）

流程：上传本批截图 → AI 识图 → 双次差分 → 逐项核对 → 入册
      → 多批累积 → 汇总分析（批间一致性 / 能否合并）→ 导出报告 / PPT

三条设计主线：
1. 批次入册：一次报告会话可容纳多批重复实验，入册不覆盖
2. 双次独立识图 + 数值差分：把"人工通读整表"降级为"只看冲突项"
3. 报告生成后做数值一致性硬校验：不依赖模型"自律"，用程序兜底

运行：streamlit run app.py
"""
from __future__ import annotations

import base64
import hashlib
import io
import json
import os
import re
import time
from collections import Counter
from datetime import datetime
from difflib import SequenceMatcher

import streamlit as st
from PIL import Image, ImageOps
from openai import (
    APIConnectionError,
    APIStatusError,
    AuthenticationError,
    OpenAI,
    RateLimitError,
)

# ---------------- 可选依赖（缺了只影响导出，不影响主流程） ----------------
try:
    from docx import Document
    from docx.oxml.ns import qn as dqn

    DOCX_OK = True
except Exception:
    DOCX_OK = False

try:
    from lxml import etree
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.oxml.ns import qn as pqn
    from pptx.util import Inches, Pt

    PPTX_OK = True
except Exception:
    PPTX_OK = False


# ======================= 配置 =======================
MAX_SIDE = 2048
MAX_BYTES = 4 * 1024 * 1024
MAX_IMAGES = 6
OCR_MAX_TOKENS = 4000
TEXT_MAX_TOKENS = 8000

PROVIDERS = {
    "DeepSeek（推荐：一个 Key 同时识图 + 分析）": {
        "base_url": "https://api.deepseek.com",
        "vision": "deepseek-flash",
        "text": "deepseek-flash",
        "env": "DEEPSEEK_API_KEY",
        "doc": "https://platform.deepseek.com/api_keys",
    },
    "智谱 AI（备选）": {
        "base_url": "https://open.bigmodel.cn/api/paas/v4",
        "vision": "glm-4.6v-flash",
        "text": "glm-4.6-flash",
        "env": "ZHIPU_API_KEY",
        "doc": "https://bigmodel.cn/usercenter/apikeys",
    },
}

# 数据类型模板：只影响「识图提示」和「分析判据」，不改代码即可换赛道。
# 选一个最接近的，再用界面上的「补充分析要求」微调；都不合适就用「通用」自己写。
DATA_TYPES = {
    "血药浓度 / 药动学（PK）": {
        "ocr_hint": "本图为药动学浓度数据，常见列为时间(h)、浓度(μg/mL)、均值、SD。"
                    "请保持时间点从小到大的顺序，不要重排。",
        "domain": """本数据为血药浓度（药动学）数据。判据与关注点：
- 达峰时间 Tmax 是否落在合理区间；峰浓度 Cmax 量级是否与给药剂量、文献值相符。
- 消除相是否呈一级动力学（log-linear）；末端 t1/2 是否稳定。半衰期用 ln2/k 计算，k 由相邻两点 lnC 之差除以时间差得到。
- 低于 LLOQ 的点不得参与均值计算，也不得用于消除相拟合。
- 浓度-时间曲线应上升至 Tmax 后单调下降；出现二次峰需说明原因（肝肠循环、重吸收、采样误差）。
- 批间比较关注：Cmax、Tmax、AUC、末端 t1/2 的批间 RSD；一般 RSD ≤ 15% 可接受。""",
    },
    "含量测定 / 纯度（HPLC、UV）": {
        "ocr_hint": "本图为含量测定或纯度数据，常见列为样品编号、称样量、峰面积、含量(%)、RSD。"
                    "请注意区分「对照品」与「供试品」，不要混淆编号。",
        "domain": """本数据为含量测定 / 纯度数据。判据与关注点：
- 平行样 RSD：常量分析一般 ≤ 2.0%，痕量分析可放宽。
- 回收率是否落在 98%–102%（或方法规定的可接受范围）内。
- 标准曲线相关系数 r 是否 ≥ 0.999，残差是否随机分布。
- 系统适用性：理论塔板数、拖尾因子、分离度是否满足方法要求。
- 含量结果必须可复算：给出计算式与代入值，不得自行换算单位。
- 批间比较关注：含量测定结果的批间 RSD 与均值偏移。""",
    },
    "细胞 / 酶活性实验": {
        "ocr_hint": "本图为细胞实验或酶活数据，常见列为组别、复孔读数、均值、SD、抑制率。"
                    "请注明每组有几个复孔。",
        "domain": """本数据为细胞 / 酶活性实验数据。判据与关注点：
- 复孔变异（CV）一般应 ≤ 10%；CV 过大说明加样或读数不稳定。
- 必须区分"复孔"与"独立重复实验"，二者不可混为一谈。把复孔当独立重复计算显著性属于伪重复。
- 对照组信号是否稳定；阳性对照是否如预期起效。
- 剂量-效应关系是否单调；IC50 / EC50 是否落在测试浓度范围内（落在范围外则为外推，不可靠）。
- 批间比较关注：IC50 / EC50、最大效应、背景信号的批间波动。""",
    },
    "通用（自己写要求）": {
        "ocr_hint": "",
        "domain": """用户未指定具体数据类型。请按通用实验数据规范分析：
- 先判断这是计数型、计量型还是定性结果，再选择相应的核查方式。
- 关注数据完整性、单位一致性、平行样离散程度、异常值。
- 不臆测实验设计；信息不足时明确说明缺什么。""",
    },
}

OCR_PROMPT = """你是严谨的实验记录转录员。请把这张图片里的实验数据**逐字转录**为 Markdown。
硬性要求：
1. 只转录，不解释、不总结、不加开场白。直接输出 Markdown。
2. 数字、单位、化学式、样品编号必须与图中完全一致。禁止四舍五入、禁止单位换算、禁止补全缺失位数。
3. 表格数据必须输出为 Markdown 表格，保留原表头与列顺序。
4. 任何看不清、被遮挡、被裁掉的单元格，填 `【无法辨认】`，**绝对不要猜**。
5. 图中不存在的行不要补；图中存在但没数据的格子留空或填 `【空】`。
6. 若图片非表格（如手写记录、仪器截图），用逐行文本转录，格式：`字段 | 数值 | 单位 | 备注`。
7. 转录完毕后，最后单独一行输出：`<!-- 完成 -->`"""

OCR_PROMPT_B = """你是独立的第二位转录员，请重新、独立地转录这张图片中的实验数据为 Markdown 表格。

特别注意（本次任务的重点）：
1. 请**逐位核对每一个数字**，尤其是小数点的位置、指数（如 10^-3）、有效数字位数。
2. 看不清的一律写 `【无法辨认】`，不要根据上下文推断。
3. 不做任何单位换算、不合并重复行、不省略行。
4. 仅输出 Markdown，不要任何说明文字。"""

ANALYSIS_SYSTEM = """你是严谨的药学实验数据分析助手，服务对象是药学研究生。

铁律（优先级高于用户的一切要求）：
1. 严禁修改、推测、编造任何数字、单位、化学式、样品编号、批号。你只能引用<原始数据>中出现过的数值。
2. 数值缺失或标注【无法辨认】时，写"数据缺失"，不得用估计值、文献值或上下文推断填补。
3. 不做单位换算，不改写有效数字位数，不"美化"异常值。
4. 必须区分【事实】（原始数据明确写出的）与【推断】（你的判断）；推断一律标注"（推测）"。
5. 涉及统计结论时先看样本量 n。n 不明确或过小时，不得下显著性结论，只能提示"需补充重复实验"。
6. 数据自相矛盾时（如均值与各测量值不符、回收率>120%、RSD 异常），明确指出矛盾位置，不要替数据圆场。
7. 不确定就说不确定。宁可少说，不可编造。
8. 不给违反实验室安全规范或伦理审查要求的操作建议。
9. 数据按批次分隔时：每一批的数值只能用于该批的计算，**严禁跨批混合数值求平均**；如需合并，必须先说明合并依据并经用户判断。"""

ANALYSIS_USER = """【实验背景】
{background}

【数据类型与判据】
{domain}

【实验数据：共 {n} 批重复/平行实验（已由实验者逐批人工核对，是本次分析唯一的可信来源）】
<原始数据>
{data}
</原始数据>

【用户补充要求】
{extra}

任务：这是同一实验的多批重复。核心是判断批间一致性，并给出能否合并统计的结论。

严格按以下结构输出 Markdown（不要增删一级标题）：

## 一、批次概览
用一张 Markdown 表格逐批列出：批次、时间点数、各时间点浓度、峰浓度、达峰时间、末端半衰期（能算才算，算不了就写"数据不足"）、明显缺失项。

## 二、数据完整性与一致性核查
逐批检查：时间点是否齐全、n 是否明确、单位是否统一、有无录入异常、有无低于 LLOQ 仍参与计算。

## 三、批间一致性（本次核心）
1. 对每个可比指标，列出各批数值、批间均值、SD、RSD%。计算过程写清楚。
2. 逐项判断 RSD 是否可接受：常规要求 RSD ≤ 15%，生物样品低浓度点可放宽至 ≤ 20%。指出超限项。
3. 明确指出是否存在离群批，以及离群的具体表现。
4. 给出结论：**可以合并 / 不可合并 / 有条件合并（写明条件）**。

## 四、结果合理性判断
结合实验背景，判断整体是否合理（合理 / 部分合理 / 不合理 / 数据不足无法判断），每条依据引用原始数值，用「」括起来。

## 五、异常与可能原因
按可能性排序，区分实验误差、操作、仪器、方法学、批间工艺差异。

## 六、改进方案
按优先级排序，每条必须可执行。

## 七、下一步实验建议
补几批、补几个重复、要不要加对照。

## 八、风险与注意事项
不得据此下什么结论、合并的风险、合规与安全问题。

写作要求：
- 引用数值必须与原始数据逐字一致，用「」标注。
- 严格按批次分别引用，不得把不同批的数值混在一起算平均。
- 无法计算 SD/RSD（如每批单次测定）时，直接写"因缺少批内重复，无法计算 RSD"，不要估算。
- 「用户补充要求」优先于本模板的通用要求，但不得违反上面的铁律。
- 全文 1000-1800 字，宁可具体，不要铺陈。"""

ANALYSIS_USER_SINGLE = """【实验背景】
{background}

【数据类型与判据】
{domain}

【实验原始数据（已由实验者逐项人工核对，是本次分析唯一的可信来源）】
<原始数据>
{data}
</原始数据>

【用户补充要求】
{extra}

请严格基于以上内容输出 Markdown，结构固定如下（不要增删一级标题）：

## 一、数据完整性核查
逐项说明：数据是否完整、有无缺失项、样本量 n 是否明确、单位是否统一、有无明显录入异常。

## 二、结果合理性判断
给出明确判断（合理 / 部分合理 / 不合理 / 数据不足无法判断），并说明依据。每条依据引用原始数值，用「」括起来。

## 三、异常与可能原因
列出异常点，按可能性排序。区分实验误差、操作问题、仪器问题、方法学问题。

## 四、改进方案
按优先级排序，每条必须可执行（写清改什么、怎么改、预期改善什么）。

## 五、下一步实验建议
建议补做哪些组、补几个重复、要不要加对照。

## 六、风险与注意事项
数据解读的边界、不能据此下什么结论、需要注意的合规或安全问题。

写作要求：
- 引用数值必须与原始数据逐字一致，用「」标注。
- 缺少实验背景导致无法判断时，直接写"因缺少 X，无法判断"，不要假设。
- 「用户补充要求」优先于本模板的通用要求，但不得违反上面的铁律。
- 全文 800-1500 字。"""


# ======================= 工具函数 =======================
def sha1_bytes(data: bytes) -> str:
    return hashlib.sha1(data).hexdigest()


def sha1_text(text: str) -> str:
    return hashlib.sha1((text or "").encode("utf-8")).hexdigest()


def drop(key: str):
    if key in st.session_state:
        del st.session_state[key]


def process_image(raw: bytes) -> tuple[bytes, str]:
    """统一转 RGB、修正 EXIF 方向、限制尺寸与字节数，返回 (jpeg字节, data_url)。"""
    img = Image.open(io.BytesIO(raw))
    img = ImageOps.exif_transpose(img)
    if img.mode not in ("RGB", "L"):
        img = img.convert("RGB")
    if max(img.size) > MAX_SIDE:
        img.thumbnail((MAX_SIDE, MAX_SIDE), Image.LANCZOS)

    buf = io.BytesIO()
    for q in (88, 80, 72, 60, 48):
        buf.seek(0)
        buf.truncate()
        img.save(buf, format="JPEG", quality=q, optimize=True)
        if buf.tell() <= MAX_BYTES:
            break
    data = buf.getvalue()
    return data, "data:image/jpeg;base64," + base64.b64encode(data).decode()


def make_client(cfg: dict) -> OpenAI:
    return OpenAI(api_key=cfg["api_key"], base_url=cfg["base_url"],
                  timeout=180.0, max_retries=2)


def friendly_error(e: Exception) -> str:
    if isinstance(e, AuthenticationError):
        return "❌ API Key 无效或已过期（401）。请检查：Key 是否复制完整、是否属于当前选择的服务商。"
    if isinstance(e, RateLimitError):
        return "⏳ 触发限流（429）。高峰期请等 30–60 秒再试；也可以关掉「双次识图差分」以减少请求。"
    if isinstance(e, APIConnectionError):
        return "🌐 无法连接 API 服务器。请检查网络 / 代理 / base_url 是否正确。"
    if isinstance(e, APIStatusError):
        code = getattr(e, "status_code", None)
        msg = (getattr(e, "message", None) or str(e))[:300]
        if code == 400:
            return ("⚠️ 请求参数错误（400）。常见原因：该模型不支持图片输入、图片过大、"
                    f"模型名与接口不匹配。\n\n技术信息：`{msg}`")
        if code == 402:
            return "💰 账户余额不足（402）。请先到控制台充值，再重试。"
        if code == 404:
            return f"🔍 模型不存在（404）。请检查模型名是否写错或已下线。\n\n技术信息：`{msg}`"
        if code == 413:
            return "📦 请求体过大（413）。请减少图片数量，或把分辨率调小。"
        if code == 429:
            return "⏳ 触发限流（429）。请稍后再试。"
        return f"⚠️ 接口返回错误（HTTP {code}）。\n\n技术信息：`{msg}`"
    return f"❌ 未预期的错误：{type(e).__name__}：{str(e)[:300]}"


def call_vision(client: OpenAI, model: str, data_url: str, prompt: str) -> str:
    resp = client.chat.completions.create(
        model=model,
        messages=[{
            "role": "user",
            "content": [
                {"type": "text", "text": prompt},
                {"type": "image_url", "image_url": {"url": data_url}},
            ],
        }],
        temperature=0,
        max_tokens=OCR_MAX_TOKENS,
    )
    return (resp.choices[0].message.content or "").strip()


def call_text(client: OpenAI, model: str, system: str, user: str) -> str:
    resp = client.chat.completions.create(
        model=model,
        messages=[
            {"role": "system", "content": system},
            {"role": "user", "content": user},
        ],
        temperature=0,
        max_tokens=TEXT_MAX_TOKENS,
    )
    return (resp.choices[0].message.content or "").strip()


NUM_RE = re.compile(r"-?\d+(?:\.\d+)?")
_ENUM_RE = re.compile(r"^\s*(?:[-*+>]\s+|\d{1,2}[.)、）]\s+)")
_EXP_RE = re.compile(r"\^\s*-?\d+")
_SUP_RE = re.compile(r"[⁰¹²³⁴⁵⁶⁷⁸⁹⁻⁺]+")


def canon_nums(text: str) -> Counter:
    """抽出所有数值并归一化（1.50 与 1.5 视为同一个）。"""
    c: Counter = Counter()
    for line in (text or "").splitlines():
        line = _ENUM_RE.sub("", line)
        line = _EXP_RE.sub("", line)
        line = _SUP_RE.sub("", line)
        for m in NUM_RE.finditer(line):
            try:
                val = float(m.group(0))
            except ValueError:
                continue
            c[f"{val:g}"] += 1
    return c


def diff_nums(a: str, b: str) -> tuple[list[str], list[str], float]:
    ca, cb = canon_nums(a), canon_nums(b)
    only_a = sorted((ca - cb).elements(), key=lambda x: float(x))
    only_b = sorted((cb - ca).elements(), key=lambda x: float(x))
    na = re.sub(r"\s+", "", a or "")
    nb = re.sub(r"\s+", "", b or "")
    ratio = SequenceMatcher(None, na, nb).ratio() if na and nb else 0.0
    return only_a, only_b, ratio


def num_agreement(a: str, b: str) -> float:
    """两次识别的「数值集合重合度」（0~1）。

    与文本相似度不同，它对排版、单位符号写法（℃ 与 °C）的差异免疫，
    更适合作为「两次识别是否一致」的判断依据。
    """
    ca, cb = canon_nums(a), canon_nums(b)
    total = max(sum(ca.values()), sum(cb.values()))
    if total == 0:
        return 0.0
    return sum((ca & cb).values()) / total


def numeric_flags(report: str, source: str) -> list[str]:
    src = set(canon_nums(source))
    out = [n for n in canon_nums(report) if n not in src]
    return sorted(out, key=lambda x: float(x))


def extract_first_table(md: str) -> list[list[str]] | None:
    rows: list[list[str]] = []
    for line in (md or "").splitlines():
        s = line.strip()
        if not (s.startswith("|") and s.endswith("|")):
            continue
        if re.fullmatch(r"\|[\s:\-|]+\|", s):
            continue
        rows.append([c.strip() for c in s.strip("|").split("|")])
    if len(rows) >= 2 and max(len(r) for r in rows) >= 2:
        return rows
    return None


def split_sections(md: str) -> list[tuple[str, str]]:
    secs: list[tuple[str, str]] = []
    title: str | None = None
    buf: list[str] = []

    def flush(t, body):
        body = body.strip()
        if body or t:
            secs.append((t or "概述", body))

    for line in (md or "").splitlines():
        m = re.match(r"^\s{0,3}#{1,6}\s+(.*)$", line)
        if m:
            flush(title, "\n".join(buf))
            title, buf = m.group(1).strip(), []
        else:
            buf.append(line)
    flush(title, "\n".join(buf))
    return [s for s in secs if s[1] or s[0]]


def iter_bullets(body: str) -> list[tuple[str, bool]]:
    out: list[tuple[str, bool]] = []
    for line in (body or "").splitlines():
        s = line.strip()
        if not s:
            continue
        m = re.match(r"^(?:[-*+]|\d{1,2}[.)、）])\s+(.*)$", s)
        if m:
            out.append((m.group(1).strip(), True))
        else:
            out.append((re.sub(r"^#+\s*", "", s), False))
    return out


def parse_blocks(body: str) -> list[tuple[str, object]]:
    """把 Markdown 段落拆成结构化块：("table", rows) / ("bullet", 文本) / ("para", 文本)。

    导出 Word / PPT 时据此把表格渲染成真正的表格，而不是把竖线当文字倒出来。
    """
    blocks: list[tuple[str, object]] = []
    lines = (body or "").splitlines()
    i = 0
    while i < len(lines):
        s = lines[i].strip()
        if s.startswith("|") and s.endswith("|"):
            rows: list[list[str]] = []
            while i < len(lines):
                t = lines[i].strip()
                if not (t.startswith("|") and t.endswith("|")):
                    break
                if not re.fullmatch(r"\|[\s:\-|]+\|", t):
                    rows.append([c.strip() for c in t.strip("|").split("|")])
                i += 1
            if len(rows) >= 2:
                blocks.append(("table", rows))
            continue
        if s:
            m = re.match(r"^(?:[-*+]|\d{1,2}[.)、）])\s+(.*)$", s)
            if m:
                blocks.append(("bullet", m.group(1).strip()))
            else:
                blocks.append(("para", re.sub(r"^#+\s*", "", s)))
        i += 1
    return blocks


# 识图结果清洗：去掉模型加的完成标记、截图窗口标题这类噪声行
_SENTINEL_RE = re.compile(r"^\s*<!--\s*完成\s*-->\s*$")
_WINDOW_RE = re.compile(
    r"^.{0,80}\.(?:xlsx|xls|docx?|csv|png|jpe?g|pdf)\s*[-–—]\s*"
    r"(?:WPS\s*表格|WPS\s*Office|Excel|Adobe|预览|Preview).*$",
    re.I,
)


def clean_ocr(text: str) -> str:
    out = []
    for line in (text or "").splitlines():
        if _SENTINEL_RE.match(line) or _WINDOW_RE.match(line.strip()):
            continue
        # 去掉 OCR 带出来的 Markdown 标题记号，避免导出后残留 "#"
        line = re.sub(r"^\s{0,3}#{1,6}\s+", "", line)
        out.append(line.rstrip())
    while out and not out[0].strip():
        out.pop(0)
    while out and not out[-1].strip():
        out.pop()
    return "\n".join(out)


# 质量浓度单位：g/mL、g/L、g/dL 等，带可选量级前缀
_CONC_UNIT_RE = re.compile(r"([kmunμµ]?)\s*g\s*/\s*(m?l|dl|m3)\b", re.I)


def _norm_prefix(pre: str) -> str:
    """µ(MICRO SIGN) 与 μ(GREEK MU)、u 全部归一成 μ，避免把排版差异误报成错误。"""
    p = (pre or "").strip().lower().replace("µ", "μ").replace("u", "μ")
    return p


def unit_scale_warnings(text: str) -> list[str]:
    """检测同一基单位下混用了不同量级前缀，例如 mg/mL 与 μg/mL 同时出现。

    刻意不做任何自动换算——只提示人工核对。换算是这行代码最不该替人做的决定。
    """
    found: dict[str, set[str]] = {}
    for m in _CONC_UNIT_RE.finditer(text or ""):
        pre = _norm_prefix(m.group(1))
        base = "g/" + m.group(2).lower()
        found.setdefault(base, set()).add(pre + "g")

    warns: list[str] = []
    for base, units in found.items():
        if len(units) > 1:
            order = {"kg": 0, "g": 1, "mg": 2, "μg": 3, "ng": 4}
            names = " / ".join(sorted(units, key=lambda u: order.get(u, 9)))
            warns.append(
                f"同一单位族（{base}）里混用了不同量级：**{names}**。"
                f"相邻量级相差 1000 倍，请确认不是漏写或多个量级混抄。"
            )
    return warns


# ======================= 批次 =======================
def batch_combined_text(batches: list[dict]) -> str:
    parts = []
    for i, b in enumerate(batches, 1):
        parts.append(
            f"===== 第 {i} 批：{b['label']}（{b['date']}，{b['n_img']} 张截图）=====\n"
            f"{b['text'].strip()}"
        )
    return "\n\n".join(parts)


def batch_table_rows(batches: list[dict]) -> list[list[str]]:
    rows = [["序号", "批次标签", "日期", "截图数", "字符数"]]
    for i, b in enumerate(batches, 1):
        rows.append([str(i), b["label"], b["date"], str(b["n_img"]), str(b["chars"])])
    return rows


def new_batch_id() -> str:
    return hashlib.sha1(f"{time.time()}-{len(st.session_state.get('batches', []))}".encode()).hexdigest()[:8]


def add_batch(text: str, label: str, names: list[str]):
    batches = st.session_state.setdefault("batches", [])
    batches.append({
        "id": new_batch_id(),
        "label": (label or "").strip() or f"第 {len(batches) + 1} 批",
        "date": datetime.now().strftime("%Y-%m-%d"),
        "images": list(names),
        "n_img": len(names),
        "text": text,
        "chars": len(text),
    })
    st.session_state.batches = batches


# ======================= 导出 =======================
def build_markdown(meta: dict, batches: list[dict], report: str, flags: list[str]) -> str:
    tbl = batch_table_rows(batches)
    L = ["# 药学实验结果分析报告", ""]
    L += [f"- **{k}**：{v}" for k, v in meta.items()]
    L += ["", "## 批次汇总", ""]
    L.append("| " + " | ".join(tbl[0]) + " |")
    L.append("|" + "|".join(["---"] * len(tbl[0])) + "|")
    for r in tbl[1:]:
        L.append("| " + " | ".join(r) + " |")
    L += ["", "## 各批原始数据（已人工核对）", ""]
    for i, b in enumerate(batches, 1):
        L += [f"### 第 {i} 批：{b['label']}（{b['date']}）", "", "```text", b["text"].strip(), "```", ""]
    L += ["---", "", (report or "").strip()]
    if flags:
        L += ["", "---", "", "## 附：数值一致性提示（系统自动检查）", "",
              "以下数值出现在报告中，但未在任何一批原始数据里找到，请人工确认是否属于推导或幻觉：", ""]
        L += [f"- `{f}`" for f in flags]
    L += ["", "---", "", "> 本报告由 AI 生成，仅供分析参考，不构成实验结论，不能替代原始实验记录。"]
    return "\n".join(L)


def _docx_set_font(doc):
    from docx.shared import Pt as _Pt
    style = doc.styles["Normal"]
    style.font.name = "宋体"
    style.font.size = _Pt(10.5)
    style.element.rPr.rFonts.set(dqn("w:eastAsia"), "宋体")


def _docx_add_table(doc, rows: list[list[str]]):
    ncol = max(len(r) for r in rows)
    t = doc.add_table(rows=len(rows), cols=ncol)
    t.style = "Table Grid"
    for i, row in enumerate(rows):
        for j in range(ncol):
            t.cell(i, j).text = row[j] if j < len(row) else ""


def build_docx(meta: dict, batches: list[dict], report: str, flags: list[str]) -> bytes:
    doc = Document()
    _docx_set_font(doc)
    doc.add_heading("药学实验结果分析报告", level=0)
    for k, v in meta.items():
        p = doc.add_paragraph()
        p.add_run(f"{k}：").bold = True
        p.add_run(str(v))

    doc.add_heading("批次汇总", level=1)
    _docx_add_table(doc, batch_table_rows(batches))

    for i, b in enumerate(batches, 1):
        doc.add_heading(f"第 {i} 批：{b['label']}（{b['date']}）", level=1)
        table = extract_first_table(b["text"])
        if table:
            _docx_add_table(doc, table)
            for ln in b["text"].splitlines():
                s = ln.strip()
                if s and not s.startswith("|"):
                    doc.add_paragraph(s)
        else:
            for ln in b["text"].splitlines():
                if ln.strip():
                    doc.add_paragraph(ln.strip())

    for title, body in split_sections(report):
        doc.add_heading(title, level=1)
        for kind, val in parse_blocks(body):
            if kind == "table":
                _docx_add_table(doc, val)
                doc.add_paragraph()
            elif kind == "bullet":
                doc.add_paragraph(val, style="List Bullet")
            else:
                doc.add_paragraph(val)

    if flags:
        doc.add_heading("附：数值一致性提示（系统自动检查）", level=1)
        doc.add_paragraph("以下数值出现在报告中但未在原始数据中找到，请人工确认：")
        for f in flags:
            doc.add_paragraph(f, style="List Bullet")

    doc.add_paragraph()
    p = doc.add_paragraph("本报告由 AI 生成，仅供分析参考，不构成实验结论，不能替代原始实验记录。")
    p.runs[0].italic = True

    bio = io.BytesIO()
    doc.save(bio)
    return bio.getvalue()


def _pptx_font(run, size: float, bold: bool = False, color=None):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = "微软雅黑"
    if color is not None:
        run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    latin = rPr.find(pqn("a:latin"))
    ea = rPr.find(pqn("a:ea"))
    if ea is None:
        ea = etree.Element(pqn("a:ea"))
        if latin is not None:
            latin.addnext(ea)
        else:
            rPr.append(ea)
    ea.set("typeface", "微软雅黑")


def _pptx_text(slide, left, top, width, height, text, size=16, bold=False,
               color=None, align=None):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True
    for i, line in enumerate((text or "").split("\n") or [""]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align is not None:
            p.alignment = align
        p.space_after = Pt(6)
        _pptx_font(p.add_run(), size, bold, color)
        p.runs[0].text = line
    return box


def build_pptx(meta: dict, batches: list[dict], report: str, flags: list[str]) -> bytes:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    accent = RGBColor(0x1F, 0x4E, 0x79)
    grey = RGBColor(0x59, 0x59, 0x59)

    def bar(slide, top=0.0, height=0.12):
        shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(top),
                                     prs.slide_width, Inches(height))
        shp.fill.solid()
        shp.fill.fore_color.rgb = accent
        shp.line.fill.background()
        shp.shadow.inherit = False

    s = prs.slides.add_slide(blank)
    bar(s, 0.0, 0.16)
    _pptx_text(s, 0.9, 2.4, 11.5, 1.5, "药学实验结果分析报告", 40, True, accent)
    _pptx_text(s, 0.9, 4.1, 11.5, 1.8,
               "\n".join(f"{k}：{v}" for k, v in meta.items()), 15, False, grey)

    # 批次汇总表
    rows = batch_table_rows(batches)
    s = prs.slides.add_slide(blank)
    bar(s, 0.0, 0.10)
    _pptx_text(s, 0.6, 0.35, 12.0, 0.8, f"实验批次（共 {len(batches)} 批）", 26, True, accent)
    shown = rows[:11]
    ncol = len(shown[0])
    shape = s.shapes.add_table(len(shown), ncol, Inches(0.6), Inches(1.4),
                               Inches(12.1), Inches(0.4 * len(shown)))
    tbl = shape.table
    for i, row in enumerate(shown):
        for j in range(ncol):
            cell = tbl.cell(i, j)
            cell.text = row[j] if j < len(row) else ""
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    _pptx_font(r, 12, i == 0)

    # 报告的每一节 → 页：表格渲染成真表格；第一张表与少量说明合并到同一页，避免两页同标题
    for title, body in split_sections(report):
        blocks = parse_blocks(body)
        tables = [v for k, v in blocks if k == "table"]
        texts = [v for k, v in blocks if k != "table"]
        sec = title[:40]

        valid: list[list[list[str]]] = []
        for tb in tables:
            rows = [[str(c)[:38] for c in r] for r in tb[:9]]
            if len(rows) >= 2 and max(len(r) for r in rows) >= 2:
                valid.append(rows)

        for ti, rows in enumerate(valid[:2]):
            ncol = min(max(len(r) for r in rows), 7)
            s = prs.slides.add_slide(blank)
            bar(s, 0.0, 0.10)
            _pptx_text(s, 0.5, 0.26, 12.3, 0.7, sec, 22, True, accent)
            shape = s.shapes.add_table(len(rows), ncol, Inches(0.5), Inches(1.05),
                                       Inches(12.3), Inches(0.42 * len(rows)))
            tbl = shape.table
            for i, row in enumerate(rows):
                for j in range(ncol):
                    cell = tbl.cell(i, j)
                    cell.text = row[j] if j < len(row) else ""
                    for p in cell.text_frame.paragraphs:
                        for r in p.runs:
                            _pptx_font(r, 10, i == 0)

            if ti == 0 and texts and len(texts) <= 2:
                ty = 1.05 + 0.42 * len(rows) + 0.16
                if ty < 6.0:
                    note = "\n".join("• " + (t[:100] + "…" if len(t) > 100 else t) for t in texts)
                    _pptx_text(s, 0.55, ty, 12.2, 7.25 - ty, note, 12, False,
                               RGBColor(0x20, 0x20, 0x20))
                    texts = []

        if texts:
            s = prs.slides.add_slide(blank)
            bar(s, 0.0, 0.10)
            _pptx_text(s, 0.6, 0.35, 12.1, 0.9, sec, 26, True, accent)
            shown_b = ["• " + (t[:110] + "…" if len(t) > 110 else t) for t in texts[:9]]
            _pptx_text(s, 0.75, 1.45, 11.9, 5.5, "\n".join(shown_b), 15, False,
                       RGBColor(0x20, 0x20, 0x20))
            if len(texts) > 9:
                _pptx_text(s, 0.75, 6.95, 11.9, 0.4,
                           f"（本节另有 {len(texts) - 9} 条，详见 Word 报告）", 11, False, grey)

    s = prs.slides.add_slide(blank)
    bar(s, 0.0, 0.16)
    _pptx_text(s, 0.9, 3.0, 11.5, 1.2, "本报告由 AI 生成，仅供分析参考", 24, True, accent)
    _pptx_text(s, 0.9, 3.9, 11.5, 1.6,
               "不构成实验结论，不能替代原始实验记录。\n请以原始记录与人工复核为准。",
               15, False, grey)

    bio = io.BytesIO()
    prs.save(bio)
    return bio.getvalue()


def build_archive(meta: dict, batches: list[dict], report: str, flags: list[str],
                  bg: str) -> str:
    payload = {
        "schema": 2,
        "meta": meta,
        "experiment_background": bg,
        "data_type": st.session_state.get("data_type", ""),
        "extra_requirements": st.session_state.get("extra_req", ""),
        "batches": [
            {"label": b["label"], "date": b["date"], "images": b["images"],
             "text": b["text"], "chars": b["chars"]}
            for b in batches
        ],
        "analysis_report": report,
        "numeric_flags": flags,
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


# ======================= 侧边栏 =======================
def sidebar() -> dict:
    st.sidebar.title("⚙️ 设置")

    prov_name = st.sidebar.selectbox("服务商", list(PROVIDERS.keys()), key="prov_name")
    p = PROVIDERS[prov_name]

    data_type = st.sidebar.selectbox(
        "数据类型", list(DATA_TYPES.keys()), key="data_type",
        help="决定识图提示与分析判据。选一个最接近的，再用页面上的「补充分析要求」微调。",
    )

    if not st.session_state.get("api_key"):
        st.session_state.api_key = os.getenv(p["env"], "")

    st.sidebar.text_input("API Key", key="api_key", type="password",
                          help="仅存在本次会话内存中，不会写入磁盘，也不会出现在导出文件里。")
    if not st.session_state.get("api_key"):
        st.sidebar.caption(f"还没有 Key？去这里申请 → {p['doc']}")

    with st.sidebar.expander("高级设置（一般不用改）", expanded=False):
        kbu, kvm, ktm = f"base_url_{prov_name}", f"vision_{prov_name}", f"text_{prov_name}"
        if kbu not in st.session_state:
            st.session_state[kbu] = p["base_url"]
        if kvm not in st.session_state:
            st.session_state[kvm] = p["vision"]
        if ktm not in st.session_state:
            st.session_state[ktm] = p["text"]
        st.text_input("Base URL", key=kbu)
        st.text_input("识图模型", key=kvm, help="必须选支持图片输入的模型。模型下线时改这里即可。")
        st.text_input("分析模型", key=ktm)

    dual = st.sidebar.checkbox("双次识图差分（推荐）", value=True,
                               help="同一张图独立识别两次，高亮数值冲突。更准一些，但每张图多一次请求。")

    with st.sidebar.expander("↩️ 恢复存档（误刷新后用）", expanded=False):
        up = st.file_uploader("选择之前导出的 JSON 存档", type=["json"], key="restore_json")
        if up is not None:
            raw_json = up.getvalue()
            sig = sha1_bytes(raw_json)
            if st.session_state.get("restored_for") != sig:
                try:
                    payload = json.loads(raw_json.decode("utf-8"))
                    bs = payload.get("batches") or []
                    st.session_state.batches = [
                        {"id": new_batch_id(), "label": b.get("label", "批次"),
                         "date": b.get("date", ""), "images": b.get("images", []),
                         "n_img": len(b.get("images", [])), "text": b.get("text", ""),
                         "chars": len(b.get("text", ""))}
                        for b in bs
                    ]
                    st.session_state.exp_bg = payload.get("experiment_background", "")
                    st.session_state.restored_for = sig
                    st.success(f"已恢复 {len(bs)} 个批次，请重新核对后使用。")
                except Exception as e:  # noqa: BLE001
                    st.error(f"存档解析失败：{e}")

    st.sidebar.divider()
    if st.sidebar.button("🗑️ 清空当前会话", use_container_width=True, key="btn_clear"):
        for k in ("img_hash", "ocr_hash", "ocr_status", "ocr_a", "ocr_b", "ocr_err",
                  "proc", "proc_hash", "report", "report_key", "exports",
                  "exports_key", "edited_text", "exp_bg", "restored_for", "batches",
                  "extra_req"):
            drop(k)
        st.session_state.upload_ver = st.session_state.get("upload_ver", 0) + 1
        st.rerun()

    st.sidebar.caption("成本参考：deepseek-flash 一次汇总分析约 3–8 分钱。")
    st.sidebar.caption("⚠️ 截图会发送至第三方 API，请勿包含受试者姓名、病历号等隐私信息。")

    return {
        "api_key": st.session_state.get("api_key", ""),
        "base_url": st.session_state.get(kbu, p["base_url"]),
        "vision_model": st.session_state.get(kvm, p["vision"]),
        "text_model": st.session_state.get(ktm, p["text"]),
        "dual": dual,
        "provider": prov_name,
        "data_type": data_type,
    }


# ======================= 识图 =======================
def run_ocr(cfg: dict, proc: list[dict], ocr_key: str):
    text_a, text_b = [], None
    hint = DATA_TYPES.get(cfg.get("data_type", ""), {}).get("ocr_hint", "")
    pa = OCR_PROMPT + (("\n\n补充说明：\n" + hint) if hint else "")
    pb = OCR_PROMPT_B + (("\n\n补充说明：\n" + hint) if hint else "")
    try:
        client = make_client(cfg)
        with st.spinner("AI 正在识别本批图片…（首次可能需要 20–60 秒）"):
            for item in proc:
                text_a.append(call_vision(client, cfg["vision_model"], item["url"], pa))
            if cfg["dual"]:
                with st.spinner("正在进行第二次独立识别，用于差分核对…"):
                    text_b = "\n\n---\n\n".join(
                        call_vision(client, cfg["vision_model"], item["url"], pb)
                        for item in proc
                    )
    except Exception as e:  # noqa: BLE001
        st.session_state.ocr_hash = ocr_key
        st.session_state.ocr_status = "failed"
        st.session_state.ocr_err = friendly_error(e)
        return

    joined = clean_ocr("\n\n---\n\n".join(text_a))
    # 空结果必须当作失败：否则界面会显示一个空白编辑器，且没有任何提示
    if not joined.strip():
        st.session_state.ocr_hash = ocr_key
        st.session_state.ocr_status = "failed"
        st.session_state.ocr_err = (
            "模型没有返回任何内容（识别结果为空）。\n\n"
            "常见原因：图片过于模糊、画面中几乎没有可读文字，或接口偶发异常。\n"
            "请点下方按钮重试；若反复为空，请换一张更清晰的图。")
        return

    if text_b:
        text_b = clean_ocr(text_b)
        if not text_b.strip():
            text_b = None

    st.session_state.ocr_hash = ocr_key
    st.session_state.ocr_status = "ok"
    st.session_state.ocr_a = joined
    st.session_state.ocr_b = text_b
    st.session_state.ocr_b_missing = bool(cfg["dual"] and text_b is None)
    st.session_state.edited_text = joined


# ======================= 主界面 =======================
def main():
    st.set_page_config(page_title="实验数据核对器", page_icon="🧪", layout="wide")
    if "upload_ver" not in st.session_state:
        st.session_state.upload_ver = 0
    if "batches" not in st.session_state:
        st.session_state.batches = []

    cfg = sidebar()

    st.title("🧪 实验数据核对器")
    st.caption("逐批上传 → 识图 → 核对 → **入册**。多批累积后一次性汇总分析，出一份报告 / PPT。")

    if st.session_state.get("flash"):
        st.success(st.session_state.flash)
        st.session_state.flash = None

    with st.expander("① 实验背景（**强烈建议填写**：不写背景，AI 无法判断结果是否合理）", expanded=True):
        st.text_area(
            "实验背景",
            key="exp_bg",
            height=110,
            label_visibility="collapsed",
            placeholder=("例：SD 大鼠单次灌胃化合物 A，50 mg/kg，n=6；0.5/1/2/4/8/12/24 h 取血，"
                         "HPLC 内标法；预期 Tmax 1–2 h、Cmax 约 1.0–1.3 μg/mL、t1/2 4–6 h。"
                         "本次共 3 批重复，目的是评估批间一致性。"),
        )
        st.text_area(
            "补充分析要求（可选）",
            key="extra_req",
            height=72,
            placeholder=("例：重点判断 24 h 点是否该剔除；按 USP 系统适用性要求核查；"
                         "不需要给统计学结论；用中文表格输出。"),
        )

    batches = st.session_state.batches
    if batches:
        st.info(f"📚 当前报告会话已有 **{len(batches)}** 批。继续上传下一批，或直接到下方做汇总分析。")

    # ---------- 上传本批 ----------
    st.subheader(f"② 上传第 {len(batches) + 1} 批截图")
    files = st.file_uploader(
        "可多选（最多 6 张），支持 JPG / PNG / WebP",
        type=["jpg", "jpeg", "png", "webp"],
        accept_multiple_files=True,
        key=f"upload_{st.session_state.upload_ver}",
        label_visibility="collapsed",
    )

    if files and len(files) > MAX_IMAGES:
        st.error(f"一次最多 {MAX_IMAGES} 张，当前 {len(files)} 张。请分批上传（分批上传正好各算一批）。")
        st.stop()

    if files:
        raw_list = [f.getvalue() for f in files]
        names = [f.name for f in files]
        img_hash = sha1_bytes(b"||".join(raw_list))

        if st.session_state.get("img_hash") != img_hash:
            st.session_state.img_hash = img_hash
            st.session_state.ocr_hash = None
            st.session_state.ocr_status = None
            drop("edited_text")

        if st.session_state.get("proc_hash") != img_hash:
            with st.spinner("正在处理图片（格式转换 / 压缩）…"):
                proc = []
                for name, raw in zip(names, raw_list):
                    try:
                        data, url = process_image(raw)
                    except Exception as e:  # noqa: BLE001
                        st.error(f"图片 `{name}` 无法处理：{e}\n\n如果是 iPhone 照片，请先在相册导出为 JPG。")
                        st.stop()
                    proc.append({"name": name, "bytes": data, "url": url,
                                 "orig_kb": max(1, len(raw) // 1024),
                                 "kb": max(1, len(data) // 1024)})
                st.session_state.proc = proc
                st.session_state.proc_hash = img_hash
        proc = st.session_state.proc

        if not cfg["api_key"]:
            st.warning("请先在左侧填写 API Key。")
            st.stop()

        # 缓存键必须包含数据类型与双次开关：否则改设置后仍沿用旧识别结果，
        # 用户会以为换了模板就重新识别了，对照实验因此失效。
        ocr_key = f"{img_hash}|{cfg['data_type']}|{int(cfg['dual'])}"
        if st.session_state.get("ocr_hash") != ocr_key:
            run_ocr(cfg, proc, ocr_key)

        if st.session_state.get("ocr_status") != "ok":
            st.error(st.session_state.get("ocr_err", "识图失败，原因未知。"))
            if st.button("🔁 重试识图", key="btn_retry_ocr"):
                st.session_state.ocr_hash = None
                st.session_state.ocr_status = None
                st.rerun()
            st.stop()

        # ---- 质量面板 ----
        ocr_a = st.session_state.get("ocr_a") or ""
        ocr_b = st.session_state.get("ocr_b")
        only_a, only_b, ratio = ([], [], 0.0)
        if cfg["dual"] and ocr_b:
            only_a, only_b, ratio = diff_nums(ocr_a, ocr_b)

        num_agree = num_agreement(ocr_a, ocr_b) if ocr_b else None
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("本批图片", f"{len(proc)} 张")
        m2.metric("识别字符", f"{len(ocr_a)}")
        m3.metric("数值一致率", f"{num_agree * 100:.1f}%" if num_agree is not None else "未启用")
        m4.metric("数值冲突", f"{len(only_a) + len(only_b)} 处",
                  delta="需人工确认" if (only_a or only_b) else None,
                  delta_color="inverse")

        if st.session_state.get("ocr_b_missing"):
            st.caption("⚠️ 第二次识别没有返回内容，本次只做了单遍识别，无法交叉校验。")

        for _w in unit_scale_warnings(ocr_a):
            st.warning("⚠️ 单位检查：" + _w)

        if cfg["dual"] and ocr_b:
            conflicts = len(only_a) + len(only_b)
            with st.expander(
                f"🔍 双次识图差分：{conflicts} 处数值不一致" + ("，请重点核对" if conflicts else "，两次结果基本一致"),
                expanded=conflicts > 0,
            ):
                st.caption("两次结果由模型独立生成。不一致的数字极可能是识别错误，优先在原图核对这几处。")
                cc1, cc2 = st.columns(2)
                with cc1:
                    st.markdown("**只在第 1 次出现**")
                    st.code(", ".join(only_a) if only_a else "—", language=None)
                with cc2:
                    st.markdown("**只在第 2 次出现**")
                    st.code(", ".join(only_b) if only_b else "—", language=None)
                if num_agree is not None and num_agree < 0.95:
                    st.error(
                        f"两次识别的数值一致率只有 {num_agree * 100:.1f}%，"
                        "说明有较多数字两次对不上。建议先核对下列冲突项；"
                        "若仍无法确认，请重新截图或分区域上传。")
                st.caption(
                    f"文本相似度 {ratio * 100:.1f}%（仅作参考：排版、单位符号差异也会拉低它，"
                    "不作为可信度判断依据）")

        # ---- 对照区 ----
        st.divider()
        st.subheader("③ 逐项核对（左侧原图 ↔ 右侧识别文本）")
        col1, col2 = st.columns([1, 1])
        with col1:
            st.markdown("**📷 原图**")
            with st.container(height=520):
                for item in proc:
                    st.image(item["bytes"],
                             caption=f"{item['name']}（{item['orig_kb']} KB → {item['kb']} KB）",
                             use_container_width=True)
            st.download_button("⬇️ 下载原图（可在系统看图器中放大）",
                               data=proc[0]["bytes"],
                               file_name=f"原图_{proc[0]['name'].rsplit('.', 1)[0]}.jpg",
                               mime="image/jpeg", key="dl_orig")
        with col2:
            st.markdown("**📝 识别结果（可直接修改；不确定的写「无法辨认」）**")
            st.text_area("识别结果", key="edited_text", height=470, label_visibility="collapsed")

        cur_text = st.session_state.get("edited_text", "")

        # ---- 入册 ----
        st.divider()
        st.subheader("④ 确认并加入本报告")
        c1, c2 = st.columns([1.2, 1])
        with c1:
            label = st.text_input("本批标签（可选）", key="batch_label",
                                  placeholder=f"例：第 {len(batches) + 1} 批 / 2026-11-19 / 平行样A")
        with c2:
            st.write("")
            st.write("")
            if st.button("✅ 我已逐项核对完毕，加入本报告", type="primary",
                         use_container_width=True, key="btn_add"):
                if len(cur_text.strip()) < 10:
                    st.error("识别文本为空，无法入册。请重新识图或手工录入。")
                else:
                    add_batch(cur_text, st.session_state.get("batch_label", ""), names)
                    st.session_state.flash = (
                        f"第 {len(st.session_state.batches)} 批已入册，可以上传下一批，或直接做汇总分析。")
                    for k in ("img_hash", "proc", "proc_hash", "ocr_hash", "ocr_status",
                              "ocr_a", "ocr_b", "ocr_err", "report", "report_key",
                              "exports", "exports_key", "batch_label"):
                        drop(k)
                    drop("edited_text")
                    st.session_state.upload_ver = st.session_state.get("upload_ver", 0) + 1
                    st.rerun()

        st.caption("提示：入册前请重点核对数值、小数点、单位、样品编号与 n 值。入册后如需修改，"
                   "可在下方批次列表中删除该批并重新上传。")
        st.stop()

    # ---------- 批次列表 ----------
    batches = st.session_state.batches
    if not batches:
        st.info("👆 先上传实验记录截图，识别、核对后点「加入本报告」。"
                "同一次实验的多张图一起传算一批；多次重复实验就分多次入册。")
        st.stop()

    st.divider()
    st.subheader(f"⑤ 已入册批次（{len(batches)} 批）")
    to_delete = None
    for i, b in enumerate(batches, 1):
        with st.expander(f"{i}. {b['label']}　·　{b['date']}　·　{b['n_img']} 张图　·　{b['chars']} 字"):
            st.code(b["text"], language=None)
            if st.button(f"🗑️ 删除第 {i} 批", key=f"del_{b['id']}"):
                to_delete = b["id"]
    if to_delete:
        st.session_state.batches = [x for x in st.session_state.batches if x["id"] != to_delete]
        st.session_state.report = None
        st.rerun()

    # ---------- 汇总分析 ----------
    st.divider()
    st.subheader("⑥ 汇总分析")
    bg = st.session_state.get("exp_bg", "")
    extra = st.session_state.get("extra_req", "")
    domain = DATA_TYPES[cfg["data_type"]]["domain"]
    combined = batch_combined_text(batches)
    akey = sha1_text(
        f"{sha1_text(combined)}|{sha1_text(bg)}|{sha1_text(extra)}"
        f"|{cfg['data_type']}|{cfg['text_model']}"
    )

    st.caption(f"将把 {len(batches)} 批数据（共 {len(combined)} 字）一次性发给模型，"
               "重点评估批间一致性与能否合并统计。")

    if st.button("🧠 开始汇总分析", type="primary", key="btn_analyze"):
        try:
            client = make_client(cfg)
            tmpl = ANALYSIS_USER if len(batches) > 1 else ANALYSIS_USER_SINGLE
            user = tmpl.format(background=bg.strip() or "（用户未提供实验背景）",
                               data=combined, n=len(batches),
                               domain=domain,
                               extra=extra.strip() or "（无）")
            with st.spinner("AI 正在分析…"):
                rep = call_text(client, cfg["text_model"], ANALYSIS_SYSTEM, user)
        except Exception as e:  # noqa: BLE001
            st.error(friendly_error(e))
        else:
            st.session_state.report = rep
            st.session_state.report_key = akey
            st.session_state.exports = None

    report = st.session_state.get("report")
    if not report:
        st.info("点击上方按钮开始分析。分析严格基于你已核对并入册的文本，不会引入外部数据。")
        st.stop()

    if st.session_state.get("report_key") != akey:
        st.warning("⚠️ 批次或实验背景已变化，下方报告已过期，请重新分析。")

    st.markdown(report)

    flags = numeric_flags(report, combined)
    if flags:
        with st.expander(f"⚠️ 数值一致性提示：报告中 {len(flags)} 个数值未在原始数据中找到", expanded=True):
            st.caption("这**不一定**是错误：推导值（均值、SD、RSD、t1/2）和来自实验背景的数字都会出现在这里。"
                       "只有当你看到完全无法解释的数值时，才说明模型可能编造了数据。")
            st.code(", ".join(flags), language=None)
    else:
        st.success("✅ 数值一致性检查通过：报告中所有数值都能在原始数据中找到。")

    st.caption("AI 分析仅供思路参考，不构成实验结论，不能替代原始实验记录。")

    # ---------- 导出 ----------
    st.divider()
    st.subheader("⑦ 导出")
    meta = {
        "生成日期": datetime.now().strftime("%Y-%m-%d"),
        "生成时间": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "批次数量": f"{len(batches)} 批",
        "识图模型": cfg["vision_model"],
        "分析模型": cfg["text_model"],
        "数据来源": "实验者逐批上传截图 + 人工逐项核对后入册",
    }

    if st.session_state.get("exports_key") != akey:
        with st.spinner("正在生成导出文件…"):
            ex = {
                "md": build_markdown(meta, batches, report, flags).encode("utf-8"),
                "json": build_archive(meta, batches, report, flags, bg).encode("utf-8"),
            }
            if DOCX_OK:
                try:
                    ex["docx"] = build_docx(meta, batches, report, flags)
                except Exception as e:  # noqa: BLE001
                    st.caption(f"Word 生成失败：{e}")
            if PPTX_OK:
                try:
                    ex["pptx"] = build_pptx(meta, batches, report, flags)
                except Exception as e:  # noqa: BLE001
                    st.caption(f"PPT 生成失败：{e}")
            st.session_state.exports = ex
            st.session_state.exports_key = akey
    ex = st.session_state.get("exports") or {}

    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    d1, d2, d3, d4 = st.columns(4)
    with d1:
        st.download_button("📄 Markdown", ex.get("md", b""), file_name=f"实验分析_{stamp}.md",
                           mime="text/markdown", use_container_width=True, key="dl_md")
    with d2:
        if "docx" in ex:
            st.download_button("📝 Word 报告", ex["docx"], file_name=f"实验分析_{stamp}.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                               use_container_width=True, key="dl_docx")
        else:
            st.button("📝 Word（未安装）", disabled=True, use_container_width=True, key="dl_docx_na")
    with d3:
        if "pptx" in ex:
            st.download_button("📊 PPT 初稿", ex["pptx"], file_name=f"实验分析_{stamp}.pptx",
                               mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                               use_container_width=True, key="dl_pptx")
        else:
            st.button("📊 PPT（未安装）", disabled=True, use_container_width=True, key="dl_pptx_na")
    with d4:
        st.download_button("💾 会话存档 JSON", ex.get("json", b""), file_name=f"存档_{stamp}.json",
                           mime="application/json", use_container_width=True, key="dl_json")

    st.caption("报告含批次汇总表 + 各批原始数据 + 汇总分析。PPT 为自动排版的初稿骨架，"
               "正式汇报前请自行调整版式与配色。")


if __name__ == "__main__":
    main()
