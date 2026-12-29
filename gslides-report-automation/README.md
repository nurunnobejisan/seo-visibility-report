# Google Slides Half-Automation Report Generator

Generates a clean, client-ready **Cogwheel Marketing — Final SEO & AI Visibility Analysis** Google Slides deck from your template URL and a single JSON data file.

## 3-Step Workflow

1. **Copy the template data file**
   ```bash
   cp client_data.template.json my_client.json
   ```
   Edit `my_client.json` with the client's real values (hotel name, domain, dates, KPIs, comp set, work completed, etc.).

2. **Preview changes safely (Dry Run)**
   ```bash
   python3 generate_report.py --data my_client.json --dry-run
   ```

3. **Generate the new Google Slides report**
   ```bash
   python3 generate_report.py --data my_client.json
   ```
   This will:
   - Copy the template deck (leaving the original dummy template untouched).
   - Delete Slide 2 (`ob_rules`).
   - Replace all dummy text, labels, KPIs, deltas (`▲ / ▼ / ●`), work completed totals, and Appendix A2 notes.
   - Print the new Google Slides URL.

## Flags
- `--template-url <URL_OR_ID>`: Override the template URL in JSON.
- `--dry-run`: Preview all replacements without modifying anything.
- `--keep-rules`: Keep the `ob_rules` slide instead of deleting it.
- `--save-batch <file.json>`: Export the generated `gslides mutate batch` JSON.
