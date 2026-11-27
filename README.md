# invoice-screenshot-summary（发票-截图配对汇总）

把「电子发票 PDF + 订单截图 + 支付截图」三类材料自动配对，生成带发票号标注的 Word 汇总文档。**不绑定任何 agent**，Claude Code / Codex / DeepSeek / WorkBuddy 等均可使用。

## 能做什么

- 逐份读取发票 PDF，提取销售方、金额、商品、订单号
- 逐张识别订单/支付截图（需 agent 能看图）
- 按「发票备注订单号 > 金额+商品吻合 > 商品规格消歧」一一配对，配对清单先给用户确认
- 生成 Word 汇总（原图嵌入仅缩显示，画质不变）：
  - **两份文档**：订单截图一份、支付截图一份
  - **合并一份**：每页同屏一张发票的订单+支付截图
  - 每页张数、图片显示尺寸可调；A4、窄边距、每页一张表格

## 安装

| Agent | 安装位置 |
|---|---|
| WorkBuddy | `C:\Users\<用户名>\.workbuddy\skills\invoice-screenshot-summary\`（macOS: `~/.workbuddy/skills/`），重启生效 |
| Claude Code / Claude Desktop | `~/.claude/skills/invoice-screenshot-summary/`（Agent Skills 格式与本项目兼容） |
| Codex CLI / DeepSeek 等无 skill 机制的 agent | 把整个文件夹放进项目目录，然后在 `AGENTS.md` 或系统提示里写一句：「涉及发票整理任务时，先读 `invoice-screenshot-summary/SKILL.md` 并按其流程执行」；或对话开始时直接让 agent 读该文件 |

统一依赖：Python 3.9+，`pip install python-docx`；PDF 提取可用环境里任意工具（pdfplumber / pypdf / pdftotext 均可）。

## 使用

准备好三类材料（发票 PDF、订单截图、支付截图，数量应一一对应），对 agent 说：

> 帮我整理发票报销。发票在 D:\报销\发票，订单截图和支付截图都在 D:\报销\截图，订单和支付各出一份文档，每页两张

或使用触发词：发票整理 / 发票报销 / 订单截图汇总 / 支付截图汇总 / 发票和截图对应。

Agent 会：提取发票 → 识别截图 → 汇报配对清单（此时可纠错）→ 问清输出选项 → 生成 Word 并交付。

**agent 看不了图也能用**：跳过自动识别，人工提供「截图文件名 ↔ 发票号」对应清单，让 agent 填入 mapping.json（格式见 `scripts/build_docx.py` 头部注释）后直接运行：

```bash
python3 scripts/build_docx.py --input mapping.json --output 订单截图汇总.docx
```

## 文件说明

```
SKILL.md                     # 入口：六步流程与约束（agent 必读）
references/docx-build.md     # WorkBuddy editor_sdk 通道的调用序列与踩坑记录（可选路径）
scripts/build_docx.py        # 跨 agent 主路径：mapping.json → Word（python-docx）
scripts/build_payload.py     # WorkBuddy 专用：mapping.json → editor_sdk 批量参数
```

## 注意

- 图片按原始文件嵌入、仅缩显示尺寸，放大查看或打印不糊
- 淘宝店铺名与发票开票方可能不同（代开/集团开票），配对以金额+商品为准，存疑项会明确标注
- 本 skill 不含任何真实发票数据；测试请用自造样例，勿上传真实票据到公开仓库
