# Attachments and analysis

[← README](../README.md)

What the MCP does with the content: reading documents, finding bills and scams, and turning mail into files. The [open-items report](open-items-report.md) has its own page.

## Attachments and documents

| Tool | What it does |
|---|---|
| `outlook_save_attachments` | Saves to `~/.outlook-web-mcp/downloads/…` and returns a **summary** per file: kind, outline, spreadsheet sheets (header, sample, CSV path), excerpt, payment slips found, reduced image preview, and a `risk` field for dangerous files. |
| `outlook_read_attachment` | Reads a saved file **in parts**: outline, one section/page/slide/sheet, or only lines matching a query (accent-insensitive), paginated. |
| `outlook_package` | Emails (by ids or filters) → folder + zip: `.eml`, attachments, an index workbook (`indice.xlsx`), CSVs, `manifest.json` with SHA-256 and a readme. |
| `outlook_export_index` | Index (JSONL, optional body excerpt) to `~/.outlook-web-mcp/exports/`. |
| `outlook_mailbox_usage` | What takes the space in a mailbox: total size, by year and size band, largest senders and sender + subject patterns, replies and duplicates. Read-only; used by [`/limpar-caixa`](backup.md#freeing-space-limpar-caixa). |
| `outlook_eml_to_pdf` | One email (id or local `.eml`) → A4 PDF with header, body as Outlook shows it, embedded images. |
| `outlook_check_files` | Checks generated `.docx`/`.xlsx`/`.zip`/folders as text: headings, tables, broken links, CRC. |

Formats: PDF through `pdftotext` (scanned pages through **Windows OCR**, pt-BR); Word/Excel/PowerPoint/`.msg`/`.epub`
through [MarkItDown](https://github.com/microsoft/markitdown); images resized and OCR'd; archives (`.zip .7z .rar .tar .gz
.iso`…) opened with limits (2000 files, 300 MB, zip-bomb ratio, no executables, no `..` paths, 2 levels deep);
HTML/text/CSV/`.eml` built in. `.doc`/`.ppt`/`.rtf`/`.odt` are not converted. Each file is converted **once** and cached
by SHA-256 in `~/.outlook-web-mcp/cache/`.

## Analysis

| Tool | What it does |
|---|---|
| `outlook_find_bills` | Payment slips (boletos: bank and utility barcodes) in bodies and attachments: due date, amount, overdue/upcoming. **Bills without a slip** come with type, short summary, amounts and due dates. **`alertas`**: duplicate amounts, CNPJ not matching the group, 90+ days overdue, a known supplier's slip paying **a different beneficiary account** (the tampered-slip scam), amounts 3× above history. Every bill email gets the threat checks and attachments one Defender scan. `xlsx: true` writes a spreadsheet; `package: true` builds the accounts-payable package. |
| `outlook_scan_threats` | **Read-only** spam/phishing/malware score 0–100 with reasons: Microsoft verdict (SCL, CAT), SPF/DKIM/DMARC, spoofed and lookalike senders, Reply-To diversion, brand claims (bank, telecom, Correios, Receita…) from a domain outside the brand, deceptive links, scam phrases, tax-guide and unsolicited-purchase scams, dangerous attachments. `defender: true` also scans attachments with Microsoft Defender. |
| `outlook_explain` | **Why** an email got its verdict: risk signals with points, type with the matching rule and snippet, amounts, due dates, payment slips with beneficiary account, CNPJs (Brazilian company ids). |
| `outlook_mark` | Your own status per email or payment slip (`pago` paid, `ignorar` ignore, `contestado` disputed…), kept locally. `action: "suppliers"` shows the supplier registry learned from payment slips; `trust`/`untrust`/`trusted` manage **trusted senders** (format signals capped at 5 points when DMARC passes). |

## Large mailboxes and saved results

| Tool | What it does |
|---|---|
| `outlook_sync` | Copies a period/folder to the local corpus (`~/.outlook-web-mcp/corpus/<mailbox>/`, or `accounts/<id>/corpus/<mailbox>/` with accounts: each account has its own copy), in parallel and resumable. `content`: `meta`, `body` (default) or `mime` (original `.eml.gz` with attachments). |
| `outlook_corpus` | Local queries with no browser: filters, regex `text`, `group_by` (from, domain, month, week, weekday, hour, folder, subject, conversation…), `ids_only`, `stats`, `clear`. |
| `offline: true` | On `find_bills`, `scan_threats`, `package`, `explain`, `fixture`, `thread`, `eml_to_pdf`: runs only from the corpus. Online reads feed the corpus automatically. |
| `outlook_result` | Reads a saved full result in parts: `path`, `where` (`valor>1000` amount, `fornecedor~corp` supplier matches, `de!~noreply` sender does not match, `risco?` has a risk, `nota!?` note is empty), `fields`, `sort`, `group_by` + `sum`, `distinct`, `format: "table"`. `list: true` lists saved results (last 300 kept). |
| `outlook_result_diff` | Any two runs, item by item (default: the previous equivalent run). |
| `outlook_fixture` | Saves a real email and today's analysis as a **local regression test** (`~/.outlook-web-mcp/fixtures`, out of git; `redact` masks emails, CPFs, phones). `check` re-runs them and lists what changed. |

## Workflows

**Thousands of emails.** Copy once, then analyze locally without the browser:

1. `outlook_sync {mailbox, since, content: "mime"}`. Resumable, and what is already there is skipped.
2. `outlook_corpus {group_by: "domain"}` / `outlook_corpus {text: "…"}` to explore.
3. `outlook_find_bills` / `outlook_scan_threats` / `outlook_package` / `outlook_explain` with `offline: true`.
4. `outlook_result` / `outlook_explain` only where needed. Repeat runs report only what changed since the last run
   (`mudancas_desde_ultima`).

**Open-items report with the email threads:** it has [its own page](open-items-report.md).

**Accounts payable.** `outlook_find_bills {mailbox, since, until, package: true}` → a folder + zip in `Downloads` with
renamed payment slips, documents per supplier, a Word summary with attention points and an Excel workbook. Mark what was paid
with `outlook_mark` so later runs move it out of the open totals.

**Changes.** Every change returns an `action_id`; `outlook_undo {action_id}` reverts it and `outlook_history` lists recent
actions. Bulk changes are two calls: a dry run that returns a `confirm_token`, then the same call with the token.
