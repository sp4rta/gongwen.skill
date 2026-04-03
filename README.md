# 公文生成 Skill

生成符合 **GB/T 9704** 标准的 Word（`.docx`）公文文档。支持 **Claude Code** 和 **Codex** 双平台接入，交互式内容整理与格式配置由 AI 完成，Python 脚本负责文档渲染。

---

## 功能特性

- **双平台支持**：Claude Code（`/公文生成`）和 Codex（`SKILL.md`）均可直接接入
- **8 种内置格式**：请示、通知、报告、函、总结、会议纪要、科技报告、工作报告
- **双输入模式**：引导式逐项填写 或 粘贴草稿由 AI 规范整理
- **格式提取**：从任意 `.docx` 提取格式配置，保存复用
- **运行时调格式**：对话中直接用自然语言修改字体、行距、页边距等参数
- **局部加粗支持**：`mixed` 块类型支持同段内部分文字加粗
- **内置字体**：`fonts/` 预置常用公文字体，Linux/WSL 自动安装

---

## 目录结构

```
gongwen_skills/
├── SKILL.md                    # Codex skill 入口（英文）
├── .codex                      # Codex 配置
├── .claude-plugin/
│   └── plugin.json             # Claude Code 插件元信息
├── skills/
│   └── 公文生成.md              # Claude Code slash command 指令文件
├── scripts/
│   ├── generate_docx.py        # Word 文档生成脚本
│   └── extract_format.py       # 从现有文档提取格式配置
├── formats/
│   ├── default.json            # 党政机关公文通用格式（GB/T 9704）
│   ├── 请示.json
│   ├── 通知.json
│   ├── 报告.json
│   ├── 函.json
│   ├── 总结.json
│   ├── 会议纪要.json
│   ├── 科技报告.json
│   └── 工作报告.json
├── fonts/
│   ├── 仿宋_GB2312.ttf
│   ├── 楷体_GB2312.ttf
│   └── 方正小标宋简.TTF
├── examples/
│   └── 测试集团人力资源部关于清明节假期新增三天假期的请示.docx
├── 生成前检查清单.md             # 文档生成前强制核查清单
└── README.md
```

---

## 安装

### 前提条件

```bash
pip install python-docx
```

Python 3.8+，`python-docx` ≥ 0.8.11。

### 字体说明

| 字体文件 | 对应字体名 | 用途 |
|---------|-----------|------|
| `仿宋_GB2312.ttf` | 仿宋GB2312 | 正文、落款、发文字号 |
| `楷体_GB2312.ttf` | 楷体GB2312 | 二级标题 |
| `方正小标宋简.TTF` | 方正小标宋简体 | 主标题、版头机关名 |
| （系统内置） | 黑体 | 一级标题 |

**Windows**：双击 `fonts/` 中的字体文件安装到系统。  
**Linux / WSL**：运行脚本时自动复制到 `~/.fonts/` 并刷新字体缓存。

---

## 接入方式

### Claude Code

将 `skills/公文生成.md` 软链接到 Claude Code 的 slash command 目录：

```bash
ln -s "$(pwd)/skills/公文生成.md" ~/.claude/commands/公文生成.md
```

安装后在 Claude Code 中输入：

```
/公文生成
```

AI 将按交互流程引导完成格式选择、内容整理、预览确认、文档生成全过程。

### Codex

Codex 自动识别项目根目录的 `SKILL.md`，无需额外配置。在对话中告知 Codex 需要生成公文即可触发该 skill。

---

## 使用流程

```
第一步：核对样例结构（如有现有文档）
  → 检查页眉页脚、标题区顺序、分隔线位置、正文起始结构

第二步：选择格式
  → 从 formats/ 中选择，或从现有 .docx 提取

第三步：选择输入模式
  A. 引导式 — 逐项填写标题、发文机关、正文、落款等
  B. 草稿模式 — 粘贴已有文字，AI 自动规范整理

第四步：AI 优化预览
  → 展示优化后全文，确认或修改

第五步：生成 .docx 文件
  → 输出文件路径
```

---

## 直接调用脚本

### 生成文档

```bash
python3 scripts/generate_docx.py \
  --content content.json \
  --format formats/通知.json \
  --output 关于XX工作的通知.docx
```

`content.json` 结构示例（通知）：

```json
{
  "issuing_authority": "XX市人民政府办公室",
  "doc_number": "X政办〔2026〕1号",
  "title": "关于加强XX工作的通知",
  "body": [
    { "type": "paragraph", "text": "各县（市、区）人民政府，市政府各部门：" },
    { "type": "h1", "text": "总体要求" },
    { "type": "paragraph", "text": "..." },
    { "type": "h2", "text": "指导思想" },
    { "type": "paragraph", "text": "..." }
  ],
  "signature": "XX市人民政府办公室",
  "date": "二〇二六年四月三日"
}
```

### 从现有文档提取格式

```bash
python3 scripts/extract_format.py \
  --input 现有公文.docx \
  --output formats/自定义格式.json \
  --name "自定义格式名称"
```

> **注意**：若源文档所有段落均使用 `Normal` 样式（无语义标题样式），提取结果中 `h1`/`h2`/`h3` 字体为默认填充值，需手工核对样例并修正。详见 `生成前检查清单.md` 第六节。

---

## 内容块类型速查

| 块类型 | 说明 |
|-------|------|
| `paragraph` | 正文段落（首行缩进2字符） |
| `h1` / `h2` / `h3` | 一/二/三级标题（按格式配置自动编号） |
| `section` | 已含手写序号的标题段，不自动编号 |
| `subtitle` | 居中副标题（期数行、副标题等） |
| `date_line` | 左对齐行（机构名、日期行） |
| `mixed` | 局部加粗段落，使用 `runs` 数组指定各片段样式 |
| `separator` | 水平分隔线（指定 `color` 和 `width_pt`） |
| `table` | 表格（`headers` + `rows`） |
| `page_break` | 强制分页 |

`mixed` 块示例：

```json
{
  "type": "mixed",
  "runs": [
    { "text": "（1）安全态势：", "bold": true },
    { "text": "本月整体态势平稳，未发生重大安全事件。", "bold": false }
  ]
}
```

---

## 格式配置字段速查

| 字段 | 说明 | 常用值 |
|-----|------|-------|
| `title.size` | 主标题字号（磅） | `22`（二号）、`36`（特大） |
| `title.color` | 主标题颜色 | `"FF0000"`（红）、省略为黑 |
| `body.size` | 正文字号 | `16`（三号） |
| `body.line_spacing_pt` | 正文固定行距 | `29` |
| `headings.h1.numbering` | 一级标题编号 | `chinese`、`""（手写）` |
| `headings.h2.numbering` | 二级标题编号 | `chinese_bracket`、`""` |
| `header.issuing_authority_color` | 版头机关名颜色 | `"red"` / `"black"` |
| `header.separator_line` | 是否显示版头分隔线 | `true` / `false` |
| `footer.page_number` | 是否显示页码 | `true` / `false` |

字号对照：`14` = 四号，`16` = 三号，`22` = 二号，`26` = 一号

---

## 生成前检查

任何文档生成前，建议逐项执行 [`生成前检查清单.md`](./生成前检查清单.md)，重点核对：

- 样例首页结构（标题区顺序、分隔线位置、页眉页脚）
- 格式配置与内容结构是否匹配
- 文种专项规范（请示须"一文一事"、函须黑色版头、报告结尾不加"请批示"等）

---

## 常见问题

**Q：生成文档字体显示异常？**  
A：Windows 请先安装 `fonts/` 中的字体；Linux/WSL 重新运行脚本会自动安装。

**Q：如何新增格式模板？**  
A：复制 `formats/default.json`，按需修改字段保存为新文件。对话中选"自定义"或用 `--format` 指定。

**Q：extract_format.py 提取的标题字体不对？**  
A：源文档若无 `Heading 1/2/3` 语义样式，脚本无法自动识别标题字体，需手工核对并修正 `formats/*.json`。

---

## 许可

本项目代码以 MIT 协议开源。`fonts/` 目录中的字体文件请遵守各自的字体授权协议。
