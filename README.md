# `diak-to-md` — Accessible Lecture Slide to Markdown + LaTeX Converter (Local Vision LLM)

Convert presentation slides (`PDF`, `PPT`, `PPTX`, `ODP`, or image folders) into **screen-reader-accessible (Orca / NVDA) Markdown + LaTeX** using any **local OpenAI-compatible Vision LLM** (such as `llama.cpp` with multimodal `mmproj` models).

## Accessibility & Usability Highlights (`v5.4`)

- **Screen-reader-friendly headings:** Every slide starts with `## N. dia`, and in-slide headings automatically demote to `###+` so screen-reader heading navigation stays clean.
- **Readable math:** Formulas are exported in LaTeX **with** a concise verbal symbol legend underneath (`--no-legend` to disable).
- **Rich visual descriptions:** Charts, plots, and diagrams are described in structured prose by default.
- **PPTX XML & OMML math hints:** Extracts native Office Math (OMML) and text hints directly from `.pptx` XML (zero extra pip packages) and drops repeated footers.
- **Resumable folders & batches:** Convert a whole folder (`demo-slides/`) or batch (`--batch demo-1.pptx demo-2.pptx`) with automatic resume on interruption, source-hash guards, and live progress reports.
- **Privacy by default:** Sends slide counters only in optional `X-Batch-*` headers — never sends filenames (`--no-batch-headers` disables counters too).

## Language

- The program's messages, `--help` text and the prompt sent to the model are in **Hungarian**, and slide headings use the Hungarian word `dia` (slide).
- The model is instructed to write its output in the language of the slide, so English slides should give English notes.

## Requirements

- Python `3.10+` (standard library only; optional `Pillow` for `--despeckle` / resizing)
- `poppler-utils` (`pdftoppm`, `pdftotext`) for PDF rendering
- `libreoffice-impress` (`soffice`) for `.ppt` / `.pptx` / `.odp` conversion
- Any local OpenAI-compatible Vision API endpoint (default: `http://127.0.0.1:8080`, override via `--url` or `LLM_URL`)
- Optional: `LLM_MODEL` forces a model name; `LLM_TEXT_ONLY_MODELS` (comma-separated) lists models to skip because they cannot read images

## Quick Start

```bash
# Single presentation
python3 src/diak_to_md.py demo.pptx

# Specific slide range (slides 1 to 3)
python3 src/diak_to_md.py demo.pptx demo.md 1 3

# Whole directory (recursive into demo-notes/)
python3 src/diak_to_md.py demo-slides/ --recursive --outdir demo-notes/

# Explicit batch
python3 src/diak_to_md.py --batch demo-1.pptx demo-2.pptx
```

## Running the Offline Test Suite

```bash
python3 tests/test_diak_to_md.py
```

All tests run against a local mock Vision HTTP server using synthetic demo PDFs, images, and PPTX files.

## Note on Development & AI Assistance

I am not an accessibility specialist — this is a hobbyist project to convert slides into screen-reader-friendly Markdown on older home GPU hardware, locally and privately. It was designed, iterated, tested, and documented with the help of AI coding assistants: **Google Antigravity (Gemini)**, **Claude**, and **Grok**.

Accessibility feedback, bug reports, and pull requests are warmly welcome!

## Contributors

- [Ogaraf](https://github.com/Ogaraf)
- [Antigravity](https://github.com/antigravity-google-bot) (Google Antigravity / Gemini)
- [Claude](https://github.com/claude)
- [Grok](https://x.ai)

## Magyar dokumentáció

Lásd: [README.hu.md](README.hu.md) és [CHANGELOG.md](CHANGELOG.md).

## License

MIT License — see [LICENSE](LICENSE).
