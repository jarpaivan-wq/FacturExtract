# FacturExtract

AI agent that extracts structured data from photographs of Chilean electronic invoices (SII format). Handles real-world conditions — variable lighting, perspective, and layout — and stores the results in a monthly-rotating Excel file, with line-item granularity per product.

Validated in production with a real client (23 invoices, diverse formats including low-resolution images).

## Architecture

FacturExtract uses a **dual-model architecture** to balance quality and cost:

| Model | Role |
|---|---|
| `claude-sonnet-4-6` | Vision — extracts all invoice fields from the image (single call) |
| `claude-haiku-4-5` | Orchestration — runs the agentic tool loop (validation, saving) |

**Processing flow:**
1. User clicks the upload box and selects the invoice image(s) to process
2. Optionally groups 2 images belonging to the same invoice
3. Image(s) converted to Base64 and sent to Sonnet for visual extraction
4. Sonnet extracts all fields in one call (max 2,000 tokens)
5. Agentic loop with Haiku runs the tools in sequence (max 4,000 tokens)
6. Data saved to Excel in a folder relative to the script
7. Real-time log with token usage report at the end of the batch

**Cost optimizations:** prompt caching on the system prompt (Sonnet), the image is never re-sent inside the agentic loop, minimal conversation history per invoice, and a single Sonnet call per invoice.

## Features

- Tkinter GUI with simple click-to-select image loading
- Groups 2 photos into a single invoice (for long invoices split across shots)
- Real-time, color-coded log panel
- Threaded processing (GUI stays responsive)
- Single-file architecture for easy portability between client machines

## Requirements

- Python 3.8+
- Anthropic API key ([console.anthropic.com](https://console.anthropic.com))
- Internet connection

## Installation

```bash
git clone https://github.com/jarpaivan-wq/FacturExtract.git
cd FacturExtract
pip install -r requirements.txt
```

Create a `.env` file in the project root:

```
ANTHROPIC_API_KEY=sk-ant-your-key-here
```

## Usage

**GUI mode (recommended):**
```bash
python facturextract.py
```

**Command line — single invoice:**
```bash
python facturextract.py invoice.jpg
```

**Command line — invoice split across 2 photos:**
```bash
python facturextract.py img1.jpg img2.jpg
```

## Output structure

Results are saved to a path relative to the script location, so the agent works on any machine without code changes:

```
facturas/YYYY/MM/facturas_YYYY_MM.xlsx
```

Each row corresponds to one product line item; invoice-level fields (date, vendor, totals, payment method) repeat across all rows belonging to that invoice. A new file is created automatically each month.

## Testing

```bash
pytest -v                    # all tests
pytest -v -m "not slow"      # skip tests that hit the real API
```

8 tests covering happy path, edge cases (special taxes), error handling (null fields), and adversarial input (prompt injection, scored with an LLM-as-judge).

## Screenshots

![FacturExtract GUI — invoice processing and cost summary](screenshots/gui.png)
*Main interface: click-to-select invoice loading, real-time processing log, and token cost breakdown.*

## Known limitations

- Extraction accuracy depends on photo quality (lighting, focus, angle)
- Designed for the Chilean SII electronic invoice format
- Multi-invoice batches are processed sequentially, not in parallel

## Project structure

```
facturextract/
├── .env                    # API key (not committed)
├── .gitignore
├── requirements.txt
├── facturextract.py        # Full agent + GUI
├── test_facturextract.py   # pytest suite
├── pytest.ini
├── README.md
└── facturas/                # Output folder (auto-created)
    └── YYYY/MM/facturas_YYYY_MM.xlsx
```

## License

MIT — see [LICENSE](LICENSE).
