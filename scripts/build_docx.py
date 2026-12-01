# build_docx.py — 跨 agent 通用的发票截图汇总文档生成器（python-docx）
# 与具体 agent 无关：Claude Code / Codex / DeepSeek / WorkBuddy 等只要能运行 Python 即可。
#
# 依赖: Python 3.9+，python-docx（pip install python-docx）
# 用法:
#   python3 build_docx.py --input mapping.json --output 汇总.docx
#
# mapping.json 结构:
# {
#   "mode":  "separate" | "merged",   # separate=单类截图文档；merged=订单+支付同页
#   "kind":  "order" | "pay",         # separate 模式必填：本档放订单截图还是支付截图
#   "items": [                        # 配对结果，一张发票一项
#     { "invoice": "1", "shop": "店铺", "item": "商品", "amount": "1.94",
#       "order_image": "C:/abs/order.png", "pay_image": "C:/abs/pay.png",
#       "pay_time": "2026-11-03 17:13:44" }
#   ],
#   "per_page": 2,                    # separate 模式每页截图数（默认2）
#   "image_width": 330, "image_height": 715   # 显示尺寸(px, 96dpi)，原图按原分辨率嵌入
# }
import argparse
import json


def require_docx():
    try:
        from docx import Document  # noqa
        return True
    except ImportError:
        raise SystemExit("缺少依赖 python-docx，请先执行: pip install python-docx")


PX_TO_EMU = 9525  # 96dpi 像素 → EMU


def caption(item, kind, brief=False):
    if brief:
        return "发票%s 实付款 ¥%s" % (item["invoice"], item["amount"])
    if kind == "order":
        return "发票%s：%s | %s | 实付款 ¥%s" % (item["invoice"], item["shop"], item["item"], item["amount"])
    if kind == "pay":
        t = item.get("pay_time", "")
        tail = ("（%s）" % t) if t else ""
        label = item.get("pay_label", "微信支付")
        return "发票%s：%s | %s | %s ¥%s%s" % (item["invoice"], item["shop"], item["item"], label, item["amount"], tail)
    return "发票%s：%s | %s | 实付款 ¥%s" % (item["invoice"], item["shop"], item["item"], item["amount"])


def chunk(items, n):
    n = max(1, int(n))
    return [items[i:i + n] for i in range(0, len(items), n)]


def set_run_font(run, size_pt, bold=False):
    from docx.shared import Pt
    from docx.oxml.ns import qn
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.name = "宋体"
    r = run._element.rPr
    if r is not None:
        rfonts = r.find(qn("w:rFonts"))
        if rfonts is None:
            rfonts = r.makeelement(qn("w:rFonts"), {})
            r.append(rfonts)
        rfonts.set(qn("w:eastAsia"), "宋体")


def add_heading(doc, text, page_break):
    from docx.shared import Pt
    p = doc.add_paragraph()
    p.paragraph_format.page_break_before = page_break
    p.paragraph_format.space_after = Pt(4)
    p.alignment = 1  # WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(text)
    set_run_font(run, 10, bold=True)


def add_image_table(doc, cells, iw, ih, cap_size=8, grid_rows=1):
    """cells: [{path, caption}] 两行结构；grid_rows=N 时图片排 N 行（上行图、下行图注交替）"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    n = len(cells)
    rows = grid_rows * 2
    per_row = (n + grid_rows - 1) // grid_rows
    table = doc.add_table(rows=rows, cols=per_row)
    try:
        table.style = "Table Grid"
    except KeyError:
        pass
    for idx, cell in enumerate(cells):
        r, col = divmod(idx, per_row)
        cimg = table.rows[r * 2].cells[col]
        p = cimg.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run()
        # 原始文件嵌入，仅设置显示尺寸（EMU）
        run.add_picture(cell["path"], width=PX_TO_EMU * iw, height=PX_TO_EMU * ih)
        ccap = table.rows[r * 2 + 1].cells[col]
        pc = ccap.paragraphs[0]
        pc.alignment = WD_ALIGN_PARAGRAPH.CENTER
        rr = pc.add_run(cell["caption"])
        set_run_font(rr, cap_size)


def build(cfg, out_path):
    from docx import Document
    from docx.shared import Mm

    mode = cfg.get("mode", "separate")
    kind = cfg.get("kind", "order")
    iw = int(cfg.get("image_width", 330))
    ih = int(cfg.get("image_height", 715))
    brief = bool(cfg.get("caption_brief", False))
    no_heading = bool(cfg.get("no_heading", False))
    cap_size = int(cfg.get("caption_size", 8))

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Mm(210), Mm(297)          # A4
    for m in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(sec, m, Mm(12.7))                                # 0.5 inch

    grid_rows = int(cfg.get("grid_rows", 1))

    if mode == "separate":
        pages = chunk(cfg["items"], cfg.get("per_page", 2))
        for pi, page in enumerate(pages):
            if not no_heading:
                nos = "、".join("发票" + it["invoice"] for it in page)
                default_label = "淘宝订单截图" if kind == "order" else "微信支付截图"
                label = cfg.get("doc_label", default_label)
                add_heading(doc, "%s（%s）" % (label, nos), page_break=pi > 0)
            elif pi > 0:
                add_heading(doc, "", page_break=True)
            cells = [{"path": it["order_image" if kind == "order" else "pay_image"],
                      "caption": caption(it, kind, brief)} for it in page]
            add_image_table(doc, cells, iw, ih, cap_size, grid_rows)
    else:  # merged：每页一张发票，左订单右支付
        for pi, it in enumerate(cfg["items"]):
            if not no_heading:
                add_heading(doc, "发票%s：%s | %s | 实付款 ¥%s | 微信支付 %s" % (
                    it["invoice"], it["shop"], it["item"], it["amount"], it.get("pay_time", "")),
                    page_break=pi > 0)
            elif pi > 0:
                add_heading(doc, "", page_break=True)
            cells = [{"path": it["order_image"], "caption": "淘宝订单截图"},
                     {"path": it["pay_image"], "caption": "微信支付截图"}]
            add_image_table(doc, cells, iw, ih, cap_size)

    doc.save(out_path)
    print("saved:", out_path)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    a = ap.parse_args()
    require_docx()
    cfg = json.load(open(a.input, encoding="utf-8"))
    build(cfg, a.output)


if __name__ == "__main__":
    main()
