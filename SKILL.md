---
name: gongwen-docx
description: Generate or revise Chinese official-document DOCX files using bundled format JSON templates, built-in fonts, and extraction scripts. Use when the user wants to draft a formal Chinese public-sector style document, convert structured content into .docx, or extract reusable formatting from an existing .docx.
---

# Gongwen DOCX

Use this skill when the user needs a formal Chinese document rendered to `.docx`, especially GB/T 9704-style layouts, reports, notices, or organization-specific templates.

## What To Use

- `scripts/generate_docx.py`: Render a document from `content.json` plus a format JSON.
- `scripts/extract_format.py`: Extract a reusable format JSON from an existing `.docx`.
- `formats/*.json`: Built-in templates.
- `fonts/`: Bundled fonts used by the format templates.
- `生成前检查清单.md`: Reusable pre-generation checklist for any document type.

## Workflow

1. Determine whether the user wants:
   - a new document generated from content
   - an existing `.docx` format extracted into a JSON template
   - an existing format JSON adjusted before generation
2. Before generating any document, check whether there is a sample `.docx` or an existing output style the user wants to follow.
   - If a sample exists, inspect its first-page structure first: header/footer usage, title block order, divider placement, document-number placement, date/signature lines, and opening body paragraphs.
   - Treat sample structure as authoritative. Do not infer layout from field names or from common public-sector document conventions.
   - Distinguish structure from styling: `formats/*.json` controls fonts, spacing, alignment, and similar visual rules, while `content.json` block order and block types determine the actual document structure.
   - Do not mechanically preserve handwritten numbering from the user's draft when the template already defines heading numbering.
   - Do not keep optional elements such as subject words, subtitle text, or intermediate headings unless the sample structure actually contains them.
   - If the extracted format makes `h1` resemble the main title or produces another obvious hierarchy error, correct the format JSON before regenerating.
3. Choose a template in `formats/` unless the user provides an existing `.docx` to extract.
4. Collect or normalize content into this structure:

```json
{
  "issuing_authority": "XX市人民政府办公室",
  "doc_number": "X政办〔2026〕1号",
  "title": "关于加强XX工作的通知",
  "body": [
    { "type": "paragraph", "text": "各有关单位：" },
    { "type": "h1", "text": "总体要求" },
    { "type": "paragraph", "text": "..." },
    { "type": "h2", "text": "工作目标" },
    { "type": "paragraph", "text": "..." },
    { "type": "h3", "text": "具体安排" },
    { "type": "paragraph", "text": "..." },
    { "type": "table", "headers": ["序号", "事项"], "rows": [["1", "示例"]] }
  ],
  "attachments": ["附件1：任务分解表"],
  "signature": "XX市人民政府办公室",
  "date": "二〇二六年四月二日",
  "subject_words": ["XX工作", "通知"]
}
```

5. If the user asks to adjust formatting in natural language, edit the chosen JSON template fields directly before generation.
6. Before final generation, verify that the first 5-8 content blocks match the target sample structure or the user-confirmed structure.
7. Write the content JSON to a temporary file, then run:

```bash
python3 scripts/generate_docx.py --content /tmp/content.json --format formats/default.json --output 输出文件.docx
```

8. If the user provides a source `.docx` and wants its style reused, run:

```bash
python3 scripts/extract_format.py --input 来源文档.docx --output formats/新格式.json --name "新格式"
```

## Content Rules

- Use `paragraph`, `h1`, `h2`, `h3` for standard prose hierarchy.
- Use `section` only when the text already contains its own visible numbering.
- Use `subtitle` for centered subheads and `date_line` for left-aligned date or organization lines.
- Use `mixed` when a single paragraph needs partial bold (e.g. bold label up to `：`, then normal body text). Provide a `runs` array: `[{"text": "（1）标题：", "bold": true}, {"text": "正文内容...", "bold": false}]`.
- Use `page_break` and `separator` only when the user explicitly needs pagination or divider lines.

## Notes

- `generate_docx.py` only renders structured content; it does not perform AI rewriting by itself.
- Interactive collection, wording normalization, and format adjustments are handled by Codex during the conversation, then passed to the scripts.
- Prefer editing `formats/*.json` over patching the Python scripts unless the user wants a new rendering capability.
- Any document generation must start with sample-structure verification when a sample or established style exists. Never assume that fields such as `issuing_authority` or `doc_number` should appear in standard positions without checking the target structure first.
