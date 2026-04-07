# Docx Reformatter

An AI-powered skill that automatically restructures and reformats messy `.docx` Word documents into clean, professional layouts with proper headings, emphasis, and image captions.

## What It Does

Ever been handed a Word document where everything is one giant flat numbered list? This skill takes that chaos and transforms it into a well-structured, visually polished document.

- **Auto-detects document structure** — identifies titles, sections, and logical groupings from content
- **Smart emphasis** — bolds key points, highlights warnings in red
- **Image captions** — adds descriptive captions under each image
- **Consistent typography** — unified fonts, sizes, and paragraph spacing
- **Page breaks** — inserts page breaks between major sections for readability

## Usage

This is a **Claude Code / Claude skill**. Add it to your skills directory:

```
~/.claude/skills/docx-reformatter/
```

Then simply give Claude a `.docx` file and say "reformat this document" or "帮我排版".

## How It Works

The skill unpacks the `.docx` file (a ZIP archive of XML), reads the document structure, analyzes content for section boundaries and emphasis cues, then rebuilds a clean document with proper formatting using `python-docx`.

## Requirements

- Python 3.x
- `python-docx` package: `pip install python-docx`

## Files

| File | Description |
|------|-------------|
| `SKILL.md` | The skill definition — instructions for CLAUDE |
| `scripts/unpack_docx.py` | Helper script to extract content from .docx files |

## License

MIT License — see [LICENSE](LICENSE) file.
