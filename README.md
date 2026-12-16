# Export Check — will this document break in Word, PowerPoint or WPS?

A .docx that looks perfect on the machine that made it can open with shifted line breaks, a blank image frame and a stale table of contents everywhere else. Export Check reads the package internals and reports what will break before you send it: missing fonts, cached TOC fields, dangling media, zero-byte images, split table rows, margins wider than the page and broken formulas.

## Install

```bash
dsh plugin --profile web add dsh-export-check
```

Then just ask in plain language, or run the slash command:

- `/xcheck`  check one file or a directory
- or ask in words and let the model pick the tool

## What it gives you

- One command for .docx, .pptx, .xlsx and .pdf, or a batch over a folder.
- Findings name the part and the field: the font that is used but not declared, the cell whose formula is cached as #DIV/0!, the relationship pointing at a file that never shipped.
- Reports only. It never rewrites your file, so a check cannot change the thing you are about to send.
- A corrupt archive is refused outright instead of half-parsed.

## Tools the model can call

| Tool | What it does | Risk |
| --- | --- | --- |
| `export_check` | check one file and list issues by severity | R0 read-only |
| `export_check_batch` | check every office file in a directory | R0 read-only |

## Commands you can type

| Command | What it does |
| --- | --- |
| `/xcheck` | check one file or a directory |

## What you actually see

```text
1 critical · 2 high · 2 medium · 1 low

[CRITICAL] X005 — Margins are wider than the page
Left plus right margin exceeds the page width, so the text area is negative. Printers clip the body or refuse the job.
  - `page 210 mm wide`
  - `left 212 mm + right 212 mm`
  - `content -213 mm`
  fix: Reduce the margins to at least fit one character per line.

[HIGH] X002 — A relationship points at a file that is not in the package
  - `word/_rels/document.xml.rels → Target="media/image1.png"`
  fix: Re-insert the image or chart in the source document and export again.
```

## Compatibility

- `dsh` >= 0.2.2-rc.5 < 0.3.0, tested on 0.2.2-rc.5. Node >= 20.
- Ships as a DSH bundle (`dsh.bundle.patch` + `cordis.patch.yml`), so `--dump-config` shows a `# == dsh-export-check` layer.
- MIT. No account, no telemetry, no backend, and no API key of its own: it uses the model DSH already has.

## Safety and data

Reads the files you point it at and writes nothing. No network.

## Limits

It checks structure, not taste: whether the layout reads well is still your call. Font availability is judged from the package, so a font installed on every machine you know of is still reported as undeclared.

---

[中文说明](./README.zh.md)
