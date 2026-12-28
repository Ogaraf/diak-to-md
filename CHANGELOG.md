# Changelog

## v5.4
- Numbered `## N. dia` slide headings with automatic inner heading demotion (`###+`), while keeping seamless resume of earlier comment-delimited `.md` outputs.
- Concise verbal formula symbol legends enabled by default (`--no-legend` to disable).
- Detailed figure and chart descriptions enabled by default.
- Directory mode (`demo-slides/`, `--recursive`, `--outdir`), natural filename sorting, and per-slide incremental progress report (`diak-to-md-jelentes.txt`).
- Repeated header/footer filtering across multi-page PDFs and PPTX slides.
- Resilient server-error handling (clean abort on sustained 5xx/409, resume without losing completed slides).

## v5.1 – v5.3
- Reasoning effort control (`--effort low|medium|high|xhigh`), retry/timeout hardening, `[INFO]`/`[SZERVER]` notice banner stripping, source-overwrite guards, and offline mock test suite.

## v4.0
- Multi-format slide input (`PDF`, `PPT`, `PPTX`, `ODP`, images) and PPTX XML / OMML math extraction.

## v1.0 – v3.0
- Initial Vision-LLM slide-to-Markdown + LaTeX conversion pipeline.
