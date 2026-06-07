# Config Format

Use JSON for repeatable report refreshes.

```json
{
  "workbook_path": "C:/reports/weekly_template.xlsx",
  "output_path": "C:/reports/out/weekly_report_2026W23.xlsx",
  "calculation_mode": "excel",
  "data_sources": {
    "metrics": {
      "type": "json",
      "path": "C:/reports/data/metrics.json"
    },
    "ops": {
      "type": "csv",
      "path": "C:/reports/data/ops.csv"
    },
    "remote": {
      "type": "web_json",
      "url": "https://example.com/api/weekly"
    },
    "xlsx_input": {
      "type": "xlsx",
      "path": "C:/reports/data/source.xlsx",
      "sheet": "Sheet1"
    }
  },
  "placeholders": [
    {
      "token": "{{WEEK_RANGE}}",
      "value": "2026-06-01 - 2026-06-07"
    },
    {
      "token": "{{TOTAL_USERS}}",
      "value_from": "metrics.total_users"
    },
    {
      "token": "{{STATUS_TEXT}}",
      "value_from": "remote.summary.status"
    },
    {
      "token": "{{TREND_IMAGE}}",
      "type": "image",
      "path": "C:/reports/images/trend.png",
      "width": 480,
      "height": 240
    }
  ],
  "cell_updates": [
    {
      "sheet": "Data",
      "cell": "B2",
      "value_from": "metrics.total_users"
    },
    {
      "sheet": "Summary",
      "cell": "D4",
      "formula": "=SUM(Data!B:B)"
    }
  ],
  "email": {
    "enabled": true,
    "mode": "draft",
    "to": ["owner@example.com"],
    "cc": ["team@example.com"],
    "subject": "Weekly Report {{WEEK_RANGE}}",
    "body_before": "Hi all,\n\nPlease see this week's report below.\n\n",
    "body_after": "\n\nRegards,",
    "paste_sheet": "Summary",
    "paste_range": "A1:H30",
    "attach_workbook": true
  }
}
```

## Field Notes

- `calculation_mode`: Use `excel` to open the workbook with Excel COM and calculate formulas after saving. Use `none` when formulas do not need recalculation.
- `data_sources`: Supported `type` values are `json`, `csv`, `xlsx`, `web_json`, and `web_text`.
- `value_from`: Dot path into loaded data, for example `metrics.total_users`. For CSV/XLSX sources, the loaded value is a list of row dictionaries.
- `placeholders`: Search every worksheet for exact token text. If the whole cell equals the token, replace the cell value directly. If the token is embedded in other text, replace it inside the string.
- `type: image`: Find the placeholder cell, clear it, and anchor the image to that cell.
- `cell_updates`: Use when a value belongs in a specific sheet/cell instead of a placeholder.
- `email.mode`: Use `draft` by default. Use `send` only when the user explicitly wants automatic sending.
- `paste_range`: Use a normal Excel address such as `A1:H30`. If omitted, the script uses the sheet's used range.
