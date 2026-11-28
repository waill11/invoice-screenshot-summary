# Word 生成细节（WorkBuddy editor_sdk / edsdk）

> **适用范围**：仅 WorkBuddy 环境的可选路径（实时预览编辑）。跨 agent 通用主路径请用 `scripts/build_docx.py`（python-docx），两者产出一致。

生成发票截图汇总文档走本地 `workbuddy-local-office-edit` skill 的 editor_sdk 通道。本文记录经过验证的调用序列与已踩过的坑。

## 调用序列（新文档）

```bash
SDK=<workbuddy-local-office-edit skill 目录>
# 1. 新建空白实例
python3 "$SDK/edsdk.py" call create_doc                       # 返回 file_id（new_doc_...）
# 2. 生成批量写入参数（用本 skill 的 scripts/build_payload.py）
python3 <本skill>/scripts/build_payload.py --input mapping.json --output args.json
# 3. 一次性写入全部块
python3 "$SDK/edsdk.py" call doc_batch_execute --json-file args.json
# 4. A4 + 0.5 英寸页边距（36pt）
python3 "$SDK/edsdk.py" call doc_modify_section file_id=<id> section_index=0 \
  page_width=595.3 page_height=841.9 top_margin=36 bottom_margin=36 left_margin=36 right_margin=36
# 5. 保存
python3 "$SDK/edsdk.py" call save_file file_id=<id> file_path="<目标.docx>"
# 6. 校验（表格数 = 页数）
python3 "$SDK/edsdk.py" call doc_list_tables file_id=<id>
```

## 文档结构（已验证）

- 每页 = 标题段 + 1 张 2 行 N 列表格：
  - 标题段：level=2、bold、font_size=10，第二页起 `page_break_before=true`（由同块内的 doc_modify_paragraph 注入锚点设置）
  - 表格上行：每格一张截图，`doc_set_table_cells` 的 cell.image.content 传**本地绝对路径**，width/height 只控制显示尺寸
  - 表格下行：每格一条 8 磅图注（发票号｜店铺｜商品｜金额｜支付时间）
- 图片显示尺寸参考：A4+36pt 边距下并排两张用 330×715px；三张用 210×455px 左右。

## 已踩过的坑（务必遵守）

1. **绝对不要在一个段落里放两张图片**（哪怕中间隔文本 run）：会触发 textbox/canvas 结构，之后该实例所有追加与批量定位全部报 "idx points past the end"，实例报废且无恢复手段。并排图片一律用表格单元格。
2. **批量循环生成多份文档时，每份用独立的参数 JSON 文件**：循环里复用同一文件名会先后覆盖，导致批量执行落到错误的实例/内容。
3. `doc_batch_execute` 失败**不回滚**已写块；失败后先 `doc_list_tables` / `doc_get_last_operable_pos` 核实实际状态再决定续写或重建，不要盲目重试（会重复写入）。
4. 写入后核对：`doc_list_tables` 的 total 应等于页数；文件大小应与嵌入图片总体积相当（几 MB 级）。明显偏小说明内容没写进去。
5. `save_file` 必须显式传 `file_path`（create_doc 产物是临时文件，省略 path 不会落到目标位置）。
6. 编辑已存在的文档前：若用户正开着预览，`present_files` 后用 `get_pool_status` 拿 UUID file_id，不要默认 `open_file`（会开孤儿实例）。文件被预览占用时 `mv`/覆盖会报 Device or resource busy——先让用户关闭预览。
7. 图片**画质保持**：一律传原始图片文件路径，由 Word 按 w/h 缩放显示；不要用任何工具重采样/压缩后再嵌入。

## 发票 PDF 信息提取

用 `workbuddy-pdf` skill 的 CLI 逐份提取文本（-f txt），从返回文本中抓取：销售方名称、价税合计（小写）、开票日期、商品名、备注里的淘宝订单号（如有）。提取结果字段顺序可能打乱，金额以「（小写）¥xx.xx」为准。

## 截图识别与配对

- 用 ViewImage 逐张识别：订单截图取店铺、商品、实付款、订单号；支付截图取金额、支付时间、收款方。
- 配对策略（按优先级）：
  1. 发票备注中的订单号 ↔ 截图上的订单号（最可靠）
  2. 金额精确一致 + 商品/店铺吻合
  3. 金额撞车时用商品规格（如 M3*8/M3*20）或店铺消歧
- 注意：淘宝店铺名与发票开票方可能不同（代开店/集团公司开票），按金额+商品匹配并在交付说明里提醒用户核对。
- 配对结果先以清单形式汇报（发票号 ↔ 订单截图文件 ↔ 支付截图文件 ↔ 金额），再生成文档。

## 文件占用坑（2026-11-28）

- 用户在腾讯文档预览打开 docx 后，文件被 editor_sdk.exe 锁定，python-docx 直接覆盖报 PermissionError，手动改名也弹「文件已在 editor_sdk.exe 中打开」。
- 解法：调 editor_sdk 的 `get_pool_status` 找到该 file_path 对应的 file_id（确认 is_dirty=false），`close_file` 关闭实例后即可覆盖/改名。
- 临时方案：先另存 `xxx_new.docx`，关闭实例后再 mv 替换。
