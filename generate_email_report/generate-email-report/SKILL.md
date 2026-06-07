---
name: generate-email-report
description: Refresh and send existing Excel weekly reports while preserving formatting. Use when Codex needs to update a local .xlsx/.xlsm weekly report from web APIs, downloaded pages, CSV/JSON/XLSX/local files, replace workbook placeholders with numbers, text, dates, or images, refresh formulas/pivots, and prepare or send an Outlook email with configured recipients, CC, subject, body, and pasted Excel content that keeps the original formatting.
---

# Generate Email Report

## Overview

Use this skill to turn an existing Excel weekly report template into a refreshed email report. Keep the user's workbook formatting intact: update cell values, placeholder cells, images, formulas, and data sheets with the smallest necessary edits, then use Excel/Outlook copy-paste when an email body must preserve the workbook's visual formatting.

## Workflow

1. Inspect the user's workbook, existing data files, and any provided configuration.
2. Confirm the data refresh method for each source: local CSV/JSON/XLSX, copied/downloaded files, webpage tables, or web APIs.
3. Create or update a JSON config based on `references/config-format.md`.
4. Run `scripts/excel_report_mailer.py` to produce a refreshed workbook and, when requested, create or send an Outlook email.
5. Open or render the workbook when possible and verify that formulas, images, merged cells, number formats, and email-pasted content look correct.

## Workbook Handling Rules

- Preserve formatting by changing only cell values unless the user explicitly asks for layout changes.
- Prefer named ranges, defined names, table names, stable sheet names, or placeholder tokens over hard-coded row/column positions.
- Use placeholders such as `{{TOTAL_SALES}}`, `{{WEEK_RANGE}}`, or `{{CHART_IMAGE}}` in the Excel template for replacement.
- For numbers and dates, write typed values instead of preformatted strings so Excel formats continue to apply.
- For formulas, either write the formula string or update source cells and let Excel calculate.
- For images, replace an image placeholder cell with an inserted picture anchored to that cell; preserve row height/column width unless resizing is configured.
- Save output to a new workbook path by default. Do not overwrite the source workbook unless the user explicitly asks.

## Data Refresh Guidance

- For local files, load the data directly from CSV, JSON, or XLSX. Keep paths in config so the refresh is repeatable.
- For webpages, use a stable API or downloaded export when available. If scraping HTML tables, document the selector or table index in config.
- For authenticated or dynamic sites, use the browser/session tools available in the environment, export the needed data to a local file, then point the config at that file.
- Normalize metrics into simple keys such as `metrics.total_revenue` or `tables.weekly_rows` before mapping them to placeholders.
- Keep transformation logic close to the config when it is simple; add a project-specific script only when calculations are too complex for direct mapping.

## Email Handling Rules

- When the user needs original Excel formatting in the email body, use Excel COM to copy the configured worksheet range and Outlook COM to paste it into the mail editor.
- Set `to`, `cc`, `subject`, and optional intro/outro body text from config.
- Create a draft by default unless the user explicitly asks to send.
- Attach the refreshed workbook when requested.
- If Outlook/Excel automation is unavailable, produce the refreshed workbook and a clear manual-send checklist instead of silently degrading formatting.

## Script

Use `scripts/excel_report_mailer.py` for the common flow:

```bash
python scripts/excel_report_mailer.py --config report_config.json
```

Common options:

```bash
python scripts/excel_report_mailer.py --config report_config.json --refresh-only
python scripts/excel_report_mailer.py --config report_config.json --draft-email
python scripts/excel_report_mailer.py --config report_config.json --send-email
```

Read `references/config-format.md` before creating a config or changing script behavior.

## Validation Checklist

- Check that every configured placeholder was replaced or intentionally left unchanged.
- Check that output workbook opens without repair prompts.
- Check that important number/date formats still display correctly.
- Check that inserted images are visible and correctly sized.
- Check that the email draft has the right recipients, CC, subject, body text, pasted Excel range, and attachment.
- If automatic send is enabled, verify with the user before running it unless the user already gave explicit send permission.
