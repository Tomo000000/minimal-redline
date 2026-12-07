# minimal-redline

**Track changes in Word contracts that look like a lawyer made them, not a diff tool.**

English · [中文](#中文)

When an AI agent edits a `.docx`, it usually either rewrites the whole paragraph (delete everything, insert everything — the reader can't see what changed) or produces a character-level diff that shreds company registration numbers into single digits. `minimal-redline` takes "this sentence → that sentence" and writes the tracked changes a human reviewer would write:

| Edit | Naive diff | minimal-redline |
|---|---|---|
| `9.2 若乙方预期交货` → `9.2 若乙方逾期交货` | ~~预~~<ins>逾</ins> (one character) | ~~预期~~<ins>逾期</ins> (the word) |
| Registration no. `…MA1H7XXX0A` → `…MA1H7YYY9B` | 4 scattered one-character changes | the whole number deleted and re-inserted |
| `RMB 100,000` → `RMB 120,000` | ~~0~~<ins>2</ins> | ~~100,000~~<ins>120,000</ins> |

It works as a plain Python CLI and as an [Agent Skill](https://docs.claude.com/en/docs/claude-code/skills) for Claude Code and other agents that read `SKILL.md`.

## What it does

- Marks only what actually changed; unchanged text stays untouched.
- Treats codes, contract numbers, amounts (incl. Chinese uppercase amounts), dates, clause numbers (`第十二条`), English words and `【placeholders】` as atomic units.
- Expands a single changed Chinese character to the word around it.
- Merges edits separated by only 1–2 characters; collapses very fragmented edits into one block.
- New text inherits the formatting of the text it replaces (bold, italic, font) but drops hidden-text flags.
- Rewrites only the XML parts it touches and copies every other part byte for byte.
- **Self-check**: after writing, it verifies that *reject all* gives back the original text and *accept all* gives the new text, and fails otherwise.

## Install

```bash
pip install lxml
git clone https://github.com/Tomo000000/minimal-redline.git
```

As a Claude Code skill:

```bash
git clone https://github.com/Tomo000000/minimal-redline.git ~/.claude/skills/minimal-redline
```

Then ask Claude to "redline this contract" and it will follow `SKILL.md`.

## Usage

```bash
# one edit
python redline.py in.docx out.docx --find "9.2 若乙方预期交货" --replace "9.2 若乙方逾期交货" --dry-run

# many edits
python redline.py in.docx out.docx edits.json --author "Your Name"
```

`edits.json`:

```json
[
  {"find": "9.2 若乙方预期交货", "replace": "9.2 若乙方逾期交货"},
  {"find": "统一社会信用代码：91310115MA1H7XXX0A", "replace": "统一社会信用代码：91310115MA1H7YYY9B"},
  {"find": "Footnote text", "replace": "New footnote text", "part": "word/footnotes.xml"}
]
```

- `find` must appear exactly once in the document — write a whole sentence, not just the changed characters.
- `--dry-run` prints each delete/insert block without writing.
- If an edit crosses a hyperlink or an existing tracked change, the script stops and tells you instead of guessing.

Tests: `pip install python-docx && python tests/test_redline.py`

Tokenisation is tuned for Chinese contracts; English text works (words are atomic) but has seen less real-world use.

## License

MIT

---

## 中文

**让 AI 在 Word 合同里做出的修订痕迹，看起来像律师手改的。**

AI 改 docx 常见两种毛病：要么整段删、整段插，客户看不出改了什么；要么按字符比对，把统一社会信用代码拆成一位一位地改。`minimal-redline` 只需要你给出「原文这一句 → 改后这一句」，删哪几个字、插哪几个字由脚本按人工修订的习惯计算：

- 只标真正变了的部分；
- 信用代码、合同编号、金额（含大写）、日期、条款号、英文单词、【占位符】整体替换；
- 只改一个汉字时按词改（预期→逾期）；
- 相隔 1–2 个字的改动合并；改得太碎时中间整块替换；
- 插入文字沿用原格式，去掉隐藏属性；
- 只替换被改的 XML 部件，写完自检：拒绝全部修订 = 原文，接受全部修订 = 改后文字。

可以当命令行用，也可以作为 Claude Code 技能（`git clone` 到 `~/.claude/skills/minimal-redline`），让 Claude「出修订稿」时自动调用。用法见上方英文部分和 [SKILL.md](SKILL.md)。

作者是做法律工作的，这个工具来自日常合同审阅。
