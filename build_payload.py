# build_payload.py — 生成发票截图汇总 Word 文档的批量写入参数
# 用法:
#   python3 build_payload.py --input mapping.json --output args.json
# mapping.json 结构:
# {
#   "file_id":  "new_doc_xxx",            # create_doc 返回的实例 id（必填）
#   "mode":     "separate" | "merged",    # separate=单类截图文档；merged=订单+支付同页
#   "kind":     "order" | "pay",          # separate 模式必填：本档放订单截图还是支付截图
#   "items": [                            # 配对结果，一张发票一项
#     { "invoice": "1", "shop": "店铺", "item": "商品", "amount": "1.94",
#       "order_image": "C:/abs/order.png", "pay_image": "C:/abs/pay.png",
#       "pay_time": "2026-11-03 17:13:44" }
#   ],
#   "per_page": 2,                        # separate 模式每页截图数（默认2）
#   "image_width": 330, "image_height": 715   # 显示尺寸(px)，原图按原分辨率嵌入
# }
# 输出: 供 `edsdk.py call doc_batch_execute --json-file <args.json>` 使用的参数文件。
# 生成后还需要:
#   1) edsdk.py call doc_modify_section file_id=<id> section_index=0 page_width=595.3 page_height=841.9 top_margin=36 bottom_margin=36 left_margin=36 right_margin=36
#   2) edsdk.py call save_file file_id=<id> file_path=<目标.docx>
import argparse
import json


def caption(item, kind):
    if kind == "order":
        return "发票%s：%s | %s | 实付款 ¥%s" % (item["invoice"], item["shop"], item["item"], item["amount"])
    if kind == "pay":
        t = item.get("pay_time", "")
        tail = ("（%s）" % t) if t else ""
        return "发票%s：%s | %s | 微信支付 ¥%s%s" % (item["invoice"], item["shop"], item["item"], item["amount"], tail)
    return "发票%s：%s | %s | 实付款 ¥%s" % (item["invoice"], item["shop"], item["item"], item["amount"])


def chunk(items, n):
    n = max(1, int(n))
    return [items[i:i + n] for i in range(0, len(items), n)]


def build(cfg):
    fid = cfg["file_id"]
    mode = cfg.get("mode", "separate")
    kind = cfg.get("kind", "order")
    iw = int(cfg.get("image_width", 330))
    ih = int(cfg.get("image_height", 715))
    blocks = []

    def page_heading(text, first):
        return {"block": "paragraph", "calls": [
            {"tool": "doc_insert_paragraph_with_text", "args": {
                "text": text, "level": 2,
                "text_format": {"bold": True, "font_size": 10}}},
            {"tool": "doc_modify_paragraph", "args": {
                "keep_with_next": True, "spacing_after": 4,
                "page_break_before": not first}}]}

    def image_table(cells_per_row):
        row1, row2 = [], []
        for col, cell in enumerate(cells_per_row, start=1):
            row1.append({"row": 1, "col": col,
                         "image": {"content": cell["path"], "width": iw, "height": ih},
                         "horizontal_align": "center"})
            row2.append({"row": 2, "col": col, "text": cell["caption"],
                         "text_format": {"font_size": 8},
                         "horizontal_align": "center"})
        return {"block": "table", "calls": [
            {"tool": "doc_insert_table", "args": {"row_count": 2, "col_count": len(cells_per_row)}},
            {"tool": "doc_set_table_cells", "args": {"cells": row1 + row2}}]}

    if mode == "separate":
        pages = chunk(cfg["items"], cfg.get("per_page", 2))
        for pi, page in enumerate(pages):
            nos = "、".join("发票" + it["invoice"] for it in page)
            label = "淘宝订单截图" if kind == "order" else "微信支付截图"
            blocks.append(page_heading("%s（%s）" % (label, nos), pi == 0))
            cells = []
            for it in page:
                cells.append({"path": it["order_image" if kind == "order" else "pay_image"],
                              "caption": caption(it, kind)})
            blocks.append(image_table(cells))
    else:  # merged：每页一张发票，左订单右支付
        for pi, it in enumerate(cfg["items"]):
            blocks.append(page_heading(
                "发票%s：%s | %s | 实付款 ¥%s | 微信支付 %s" % (
                    it["invoice"], it["shop"], it["item"], it["amount"], it.get("pay_time", "")),
                pi == 0))
            cells = [
                {"path": it["order_image"], "caption": "淘宝订单截图"},
                {"path": it["pay_image"], "caption": "微信支付截图"},
            ]
            blocks.append(image_table(cells))

    return {"file_id": fid, "blocks": blocks}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--output", required=True)
    a = ap.parse_args()
    cfg = json.load(open(a.input, encoding="utf-8"))
    payload = build(cfg)
    with open(a.output, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False)
    print("blocks:", len(payload["blocks"]), "->", a.output)


if __name__ == "__main__":
    main()
