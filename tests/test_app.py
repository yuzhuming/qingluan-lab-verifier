# -*- coding: utf-8 -*-
"""对 app.py 的纯逻辑、图片管线与导出做真实校验（无需安装 streamlit / openai）。"""
import base64
import importlib.util
import io
import json
import random
import sys
import types
from pathlib import Path

# ---------- stub: streamlit ----------
class _SS(dict):
    """模拟 Streamlit 的 session_state：支持 st.session_state.key 与 [key]。"""

    def __getattr__(self, k):
        try:
            return self[k]
        except KeyError:
            raise AttributeError(k)

    def __setattr__(self, k, v):
        self[k] = v

    def __delattr__(self, k):
        del self[k]


st_stub = types.ModuleType("streamlit")
st_stub.session_state = _SS()
st_stub.__getattr__ = lambda name: (lambda *a, **k: None)
sys.modules["streamlit"] = st_stub

# ---------- stub: openai ----------
oa = types.ModuleType("openai")


class _APIError(Exception):
    pass


for _n in ("AuthenticationError", "RateLimitError", "APIConnectionError", "APIStatusError"):
    setattr(oa, _n, type(_n, (_APIError,), {}))


class OpenAI:
    def __init__(self, **kw):
        self.kw = kw


oa.OpenAI = OpenAI
oa.APIError = _APIError
sys.modules["openai"] = oa

# ---------- load app.py ----------
APP_PATH = Path(__file__).resolve().parent.parent / "app.py"
spec = importlib.util.spec_from_file_location("app_under_test", APP_PATH)
app = importlib.util.module_from_spec(spec)
sys.modules["app_under_test"] = app
spec.loader.exec_module(app)

from PIL import Image  # noqa: E402

ok, fail = 0, 0


def check(name, cond, extra=""):
    global ok, fail
    if cond:
        ok += 1
        print(f"  PASS  {name}")
    else:
        fail += 1
        print(f"  FAIL  {name}  {extra}")


def open_jpeg(url_bytes):
    assert url_bytes.startswith("data:image/jpeg;base64,")
    return Image.open(io.BytesIO(base64.b64decode(url_bytes.split(",", 1)[1])))


print("\n[1] 图片预处理")
buf = io.BytesIO()
img = Image.new("RGBA", (800, 600), (200, 30, 40, 255))
for x in range(0, 200):
    for y in range(0, 100):
        img.putpixel((x, y), (200, 30, 40, 0))
img.save(buf, "PNG")
data, url = app.process_image(buf.getvalue())
decoded = open_jpeg(url)
check("RGBA → JPEG/RGB", decoded.format == "JPEG" and decoded.mode == "RGB")
check("像素确实写入了（非空图）", decoded.getpixel((600, 400))[0] > 150)

pimg = Image.new("RGB", (500, 400), (10, 120, 200)).convert("P")
buf = io.BytesIO()
pimg.save(buf, "PNG")
try:
    app.process_image(buf.getvalue())
    check("P 模式不再报 cannot write mode P", True)
except Exception as e:
    check("P 模式不再报错", False, str(e))

buf = io.BytesIO()
Image.new("CMYK", (400, 300), (0, 0, 0, 0)).save(buf, "JPEG")
check("CMYK → RGB", open_jpeg(app.process_image(buf.getvalue())[1]).mode == "RGB")

buf = io.BytesIO()
Image.new("LA", (300, 200), (128, 255)).save(buf, "PNG")
check("LA → RGB", open_jpeg(app.process_image(buf.getvalue())[1]).mode == "RGB")

buf = io.BytesIO()
Image.new("RGB", (5000, 3000), (120, 120, 120)).save(buf, "PNG")
d2, u2 = app.process_image(buf.getvalue())
check("最长边压到 <= 2048", max(open_jpeg(u2).size) <= 2048)

buf = io.BytesIO()
noisy = Image.new("RGB", (2048, 2048))
px = noisy.load()
rnd = random.Random(1)
for i in range(0, 2048, 2):
    for j in range(0, 2048, 2):
        v = rnd.randint(0, 255)
        px[i, j] = (v, v, v)
noisy.save(buf, "PNG")
d3, _ = app.process_image(buf.getvalue())
check("大图字节数 <= 4MB", len(d3) <= 4 * 1024 * 1024, f"{len(d3)/1024/1024:.2f}MB")

print("\n[2] 数值校验")
c = app.canon_nums("1.50 mg，1.5 mg；n=6；-2.0；10^-3")
check("1.50 与 1.5 归一化合并", c["1.5"] == 2, dict(c))
check("负号保留", c["-2"] == 1)
check("行首 1.50 不被当列表序号", c.get("50", 0) == 0, dict(c))
check("科学计数不产生多余 -3", c.get("-3", 0) == 0, dict(c))

oa_, ob_, ratio = app.diff_nums("AUC 12.5\nCmax 1.20", "AUC 12.5\nCmax 1.02")
check("差分抓到小数点篡改", oa_ == ["1.2"] and ob_ == ["1.02"], (oa_, ob_))
check("差分给出相似度", 0 < ratio < 1)
check("幻觉数值被标记", app.numeric_flags("AUC 12.5，回收率 99.9%", "AUC 12.5") == ["99.9"])

print("\n[3] Markdown 解析")
raw1 = "| 时间(h) | 浓度(μg/mL) |\n|---|---|\n| 0.5 | 0.82 |\n| 1 | 1.15 |"
tbl = app.extract_first_table(raw1)
check("抽取表格并跳过分隔行", tbl is not None and len(tbl) == 3 and tbl[0][0] == "时间(h)")
secs = app.split_sections("## 一、核查\n内容A\n## 二、结论\n- 点1\n- 点2")
check("按标题切段", [s[0] for s in secs] == ["一、核查", "二、结论"])
check("列表项识别", [t for t, b in app.iter_bullets(secs[1][1])] == ["点1", "点2"])

print("\n[4] 批次聚合")
st_stub.session_state.clear()
st_stub.session_state["batches"] = []
app.add_batch("批次一的数据 0.82", "平行样A", ["a.png", "b.png"])
app.add_batch("批次二的数据 0.79", "", ["c.png"])
bs = st_stub.session_state["batches"]
check("入册追加而非覆盖", len(bs) == 2, len(bs))
check("标签留空时自动编号", bs[1]["label"] == "第 2 批", bs[1]["label"])
check("记录图片数与字符数", bs[0]["n_img"] == 2 and bs[0]["chars"] == len("批次一的数据 0.82"))
combined = app.batch_combined_text(bs)
check("汇总文本含批次分隔与标签",
      "第 1 批：平行样A" in combined and "第 2 批" in combined and "0.79" in combined)
check("汇总文本保留两批全部数据", "0.82" in combined and "0.79" in combined)
rows = app.batch_table_rows(bs)
check("批次汇总表 1 表头 + 2 行", len(rows) == 3 and rows[0][0] == "序号", rows)

print("\n[5] 导出")
report = ("## 一、批次概览\n表格略。\n## 二、数据完整性核查\n数据完整，n=6。\n"
          "## 三、批间一致性\n批间 RSD 为 4.2%，「0.82」与「0.79」接近。\n- 可合并\n- 无离群批")
meta = {"生成日期": "2026-11-20", "批次数量": "2 批", "分析模型": "deepseek-flash"}

md = app.build_markdown(meta, bs, report, ["0.805"])
check("Markdown 含批次汇总表", "| 序号 | 批次标签 | 日期 |" in md)
check("Markdown 含各批原始数据", "批次一的数据 0.82" in md and "批次二的数据 0.79" in md)
check("Markdown 含分析正文与免责声明",
      "三、批间一致性" in md and "不能替代原始实验记录" in md)

if app.DOCX_OK:
    b = app.build_docx(meta, bs, report, ["0.805"])
    from docx import Document
    d = Document(io.BytesIO(b))
    check("Word 合法且可重开", b[:2] == b"PK" and len(d.paragraphs) > 5)
    check("Word 含批次表 + 已入册批次数据表", len(d.tables) >= 1, len(d.tables))
else:
    check("python-docx 可用", False)

if app.PPTX_OK:
    b = app.build_pptx(meta, bs, report, ["0.805"])
    from pptx import Presentation
    prs = Presentation(io.BytesIO(b))
    check("PPT 合法且可重开", b[:2] == b"PK" and len(prs.slides) > 3)
    check("PPT 页数 = 封面+批次表+3节+结尾", len(prs.slides) == 6, len(prs.slides))
    txt = " ".join(sh.text_frame.text for s in prs.slides for sh in s.shapes
                   if sh.has_text_frame)
    check("PPT 封面含标题", "药学实验结果分析报告" in txt)
else:
    check("python-pptx 可用", False)

arch = json.loads(app.build_archive(meta, bs, report, ["0.805"], "背景若干"))
check("存档 schema=2 且含 2 个批次",
      arch["schema"] == 2 and len(arch["batches"]) == 2)
check("存档保留实验背景与报告",
      arch["experiment_background"] == "背景若干" and "批间一致性" in arch["analysis_report"])

print("\n[6] 报告内表格 / OCR 清洗")
bl = app.parse_blocks("说明文字\n| a | b |\n|---|---|\n| 1 | 2 |\n- 要点")
check("分块顺序：段落 → 表格 → 列表", [k for k, _ in bl] == ["para", "table", "bullet"],
      [k for k, _ in bl])
check("表格块保留两行数据", bl[1][1] == [["a", "b"], ["1", "2"]], bl[1][1])

noisy = "PK-2026-1118-03.xlsx - WPS 表格\n真实数据 0.82\n<!-- 完成 -->"
check("清洗掉截图窗口标题与完成标记", app.clean_ocr(noisy) == "真实数据 0.82",
      repr(app.clean_ocr(noisy)))
check("清洗掉 OCR 带出的 # 标题记号",
      app.clean_ocr("# 化合物 A 记录\n数据 0.82") == "化合物 A 记录\n数据 0.82",
      repr(app.clean_ocr("# 化合物 A 记录\n数据 0.82")))

report2 = ("## 一、批次概览\n| 批次 | 时间点数 | Cmax |\n|---|---|---|\n| 1 | 7 | 1.18 |\n| 2 | 7 | 1.15 |\n"
           "## 三、批间一致性\n- 可合并\n- RSD 3.2%")
if app.DOCX_OK:
    from docx import Document
    d2 = Document(io.BytesIO(app.build_docx(meta, bs, report2, [])))
    check("报告内表格渲染成 Word 真表格", len(d2.tables) == 2, len(d2.tables))
    rt = d2.tables[-1]
    check("报告表格 3 行 × 3 列且内容正确",
          len(rt.rows) == 3 and len(rt.columns) == 3 and rt.cell(1, 2).text == "1.18",
          (len(rt.rows), len(rt.columns), rt.cell(1, 2).text))
    bad = [p.text for p in d2.paragraphs if p.text.strip().startswith("|")]
    check("Word 正文不再出现原始竖线行", not bad, bad[:2])
if app.PPTX_OK:
    from pptx import Presentation
    prs2 = Presentation(io.BytesIO(app.build_pptx(meta, bs, report2, [])))
    tbl_n = sum(1 for s in prs2.slides for sh in s.shapes if sh.has_table)
    check("PPT 含真表格（批次表 + 报告表）", tbl_n >= 2, tbl_n)

    report3 = "## 一、批次概览\n| a | b |\n|---|---|\n| 1 | 2 |\n- 只有一条说明"
    prs3 = Presentation(io.BytesIO(app.build_pptx(meta, bs, report3, [])))
    check("表格与单条说明合并同页（不产生重复标题页）",
          len(prs3.slides) == 4, len(prs3.slides))

print("\n[7] 数据类型模板")
check("内置模板 >= 4 个且都带 domain",
      len(app.DATA_TYPES) >= 4 and all("domain" in v for v in app.DATA_TYPES.values()),
      len(app.DATA_TYPES))
check("血药浓度模板含 RSD 判据",
      "RSD" in app.DATA_TYPES["血药浓度 / 药动学（PK）"]["domain"])

try:
    out = app.ANALYSIS_USER.format(background="BG", data="DATA", n=2,
                                   domain="DOMAIN-X", extra="EXTRA-Y")
    check("多批模板可正常格式化",
          "DOMAIN-X" in out and "EXTRA-Y" in out and "共 2 批" in out)
except Exception as e:
    check("多批模板可正常格式化", False, repr(e))

try:
    out1 = app.ANALYSIS_USER_SINGLE.format(background="BG", data="DATA", n=1,
                                           domain="DOMAIN-X", extra="EXTRA-Y")
    check("单批模板可正常格式化", "DOMAIN-X" in out1 and "EXTRA-Y" in out1)
except Exception as e:
    check("单批模板可正常格式化", False, repr(e))

print("\n[8] 单位量级检查")
check("同一单位不报警",
      app.unit_scale_warnings("0.82 μg/mL\n1.15 μg/mL") == [])
check("mg/mL 与 μg/mL 混用要报警",
      len(app.unit_scale_warnings("0.82 mg/mL\n1.15 μg/mL")) == 1,
      app.unit_scale_warnings("0.82 mg/mL\n1.15 μg/mL"))
check("µ(U+00B5) 与 μ(U+03BC) 视为同一单位，不报警",
      app.unit_scale_warnings("0.82 µg/mL\n1.15 μg/mL") == [],
      app.unit_scale_warnings("0.82 µg/mL\n1.15 μg/mL"))
check("g/L 与 mg/L 也算混用",
      len(app.unit_scale_warnings("1.2 g/L\n800 mg/L")) == 1)
check("报警文案含具体单位",
      "mg" in app.unit_scale_warnings("1 mg/mL\n1 μg/mL")[0])
check("空文本不崩", app.unit_scale_warnings("") == [])

print("\n[9] 数值一致率")
check("完全相同 → 1.0", app.num_agreement("0.82 1.15", "0.82 1.15") == 1.0)
check("单位符号不同但数值相同 → 不受影响",
      app.num_agreement("32.5℃ 33℃", "32.5°C 33°C") == 1.0)
check("部分重合 → 0.5", app.num_agreement("1 2", "2 3") == 0.5)
check("完全不重合 → 0.0", app.num_agreement("1 2 3 4", "9 8 7 6") == 0.0)
check("空文本 → 0.0", app.num_agreement("", "") == 0.0)
check("文本差异大但数值一致 → 仍为 1.0（这是它相对文本相似度的优势）",
      app.num_agreement("A: 1, 2 | B: 3", "1\n2\n3\n（格式完全不同）") == 1.0)

print(f"\n结果：{ok} 通过 / {fail} 失败")
sys.exit(1 if fail else 0)
