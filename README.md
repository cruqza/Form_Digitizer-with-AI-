# Form Digitizer: handwritten forms to Excel

Pipeline: **scan → clean image → Gemini reads handwriting → validate → Excel with flagged cells**

## Setup (once)
1. Install Python 3.10 or newer, then: `pip install -r requirements.txt`
2. Get a free Gemini API key at https://aistudio.google.com/api-keys
3. Set it:
   - Windows: `setx GEMINI_API_KEY "your-key"` (then open a new terminal)
   - Mac/Linux: `export GEMINI_API_KEY="your-key"`

## Use
1. Edit `config.yaml` so the `fields` match your paper form (one field = one Excel column).
2. Put the photos or scans in a folder, for example `scans/`. JPG, PNG and PDF all work; one page = one form.
3. Try it without the API first: `python pipeline.py scans -o test.xlsx --mock`
4. Real run: `python pipeline.py scans -o records.xlsx`

## Reading the output
- **Data** sheet: one row per form. **Yellow** = the AI wasn't sure. **Red** = invalid or missing. Hover over a cell to see why.
- **Review** sheet: every flagged cell in one list. Check these against the paper.
- `needs_review = YES`: filter on it to see only the rows to check.

## Free-tier notes
- `requests_per_minute` in the config throttles calls. Set it from your limits in AI Studio (Rate limits page).
- Each result is cached in `.cache/`. If you hit the daily limit, run the same command tomorrow and it continues where it stopped.
- Use `--save-preprocessed` to see the cleaned images the AI receives.

## Photo tips (biggest accuracy gain)
Lay the page flat in daylight, fill the frame, no shadows, one page per photo.

## Scaling later
- Paid tier: change `model:` in the config and raise `requests_per_minute`.
- Large volumes: swap to the Gemini Batch API (cheaper, asynchronous).
- Add a web upload page (FastAPI or Streamlit) so staff can snap and upload from a phone.
- Measure accuracy: hand-type 30 forms and compare them with the output, field by field.
