# Document Review Agent

A Claude-powered agent that reviews and edits Word documents (.docx). It automatically fixes spelling and grammar errors, and flags anything that needs your judgment as comments.

> **Data notice:** This tool sends document text content to Anthropic's Claude API for review. Do not use it for confidential, HR, legal, or client-restricted documents without appropriate authorization.

## What It Does

1. **Reads** your .docx file (including text, tables, and image locations)
2. **Sends** the extracted text to Claude for professional review (Pass 1: prose; Pass 2: table/number verification)
3. **Fixes** spelling, grammar, and punctuation errors automatically
4. **Flags** unclear content, missing info, cross-reference mismatches, and style concerns as comments
5. **Verifies** table math, cost totals, date labels, and cross-table consistency
6. **Saves** a new copy with tracked changes so you can accept/reject each edit in Word

## Quick Start (5 minutes)

### Step 1: Install Python

If you don't have Python installed, download it from [python.org](https://www.python.org/downloads/). Make sure to check "Add Python to PATH" during installation.

To verify it's installed, open a terminal and run:
```
python --version
```
You should see something like `Python 3.11.x` or higher.

### Step 2: Install Required Packages

Open a terminal, navigate to this folder, and run:
```
pip install anthropic python-docx
```

This installs two packages:
- `anthropic` — the official Claude API client
- `python-docx` — reads and writes Word documents

### Step 3: Get Your Claude API Key

1. Go to [console.anthropic.com](https://console.anthropic.com/)
2. Sign up or log in
3. Navigate to "API Keys" in the sidebar
4. Click "Create Key"
5. Copy the key (it starts with `sk-ant-`)

### Step 4: Set Your API Key

**Option A: Create a .env file** (recommended)

Copy the included template:
```
cp .env.example .env
```
Then open `.env` and replace `Your_API_Key_Here` with your actual key:
```
ANTHROPIC_API_KEY=sk-ant-your-key-here
```

**Option B: Set an environment variable**

On Mac/Linux:
```
export ANTHROPIC_API_KEY=sk-ant-your-key-here
```

On Windows:
```
set ANTHROPIC_API_KEY=sk-ant-your-key-here
```

### Step 5: Run It!

```
python review_agent.py sample_document.docx
```

This will create `sample_document_reviewed.docx` in the same folder with tracked changes and comments.

## File Structure

```
doc-review-agent/
├── review_agent.py       # Terminal (CLI) app — run from the command line
├── review_app.py         # Desktop (GUI) app — double-click to open
├── doc_utils.py          # Helper functions for .docx handling
├── system_prompt.txt     # Instructions for Claude (customize this!)
├── sample_document.docx  # A test document with intentional errors
├── Review Document.bat   # Windows launcher for the GUI app
├── Review Document.vbs   # Silent Windows launcher (no console window)
├── setup.bat             # First-time setup script
├── .env.example         # API key template — copy to .env and fill in
├── .gitignore           # Files git should ignore (incl. your real .env)
├── LICENSE              # MIT License
└── README.md            # You're reading it
```

## Customizing the Agent

### Change What Claude Looks For

Edit `system_prompt.txt` to change Claude's review behavior. For example, you could add:
- Industry-specific terminology to watch for
- Your organization's style guide rules
- Specific formatting requirements

### Change the Claude Model

In `review_agent.py`, change the `MODEL` variable:
```python
MODEL = "claude-sonnet-4-6"     # Good balance of speed and quality (default)
MODEL = "claude-opus-4-6"       # Best quality, slower and more expensive
MODEL = "claude-haiku-4-5"      # Fastest and cheapest, good for simple docs
```

### Cost Estimates

Approximate cost per document review (varies by document length):

| Model | 1-page doc | 5-page doc | 20-page doc |
|-------|-----------|-----------|-------------|
| Haiku 4.5 | ~$0.01 | ~$0.03 | ~$0.10 |
| Sonnet 4.6 | ~$0.05 | ~$0.15 | ~$0.50 |
| Opus 4.6 | ~$0.10 | ~$0.40 | ~$1.50 |

## How It Works (For the Curious)

This agent uses a two-pass review pattern:

1. **Extract** — `python-docx` reads the .docx and extracts paragraph text, table data, and image locations
2. **Pass 1: Prose review** — The full document text is sent to Claude with instructions to fix errors and flag issues, returning structured JSON
3. **Pass 2: Table verification** — Only tables and nearby context are sent in a second, focused call that checks math, cross-references figures, and flags date/year inconsistencies
4. **Apply** — Fixes are applied as Word tracked changes (strikethrough + insertion), and flagged items become Word comments
5. **Save** — A new .docx is saved so your original is never modified

## Known Limitations

- **Comment anchoring** — Comments are attached to the entire paragraph, not to the specific highlighted text. This is a python-docx limitation; precise text-range anchoring requires lower-level XML work. Comments will appear in the correct area but may feel imprecise.
- **Table edits** — Issues found in tables are surfaced as comments on the nearest paragraph, since table cells cannot be targeted with tracked changes through the current editing approach. The comment text explains which table and cell is affected.
- **Launcher scripts** — The `.bat` and `.vbs` launchers assume Python is installed and available on PATH. If Python is installed in a non-standard location, users may need to run `python review_app.py` directly.

## Troubleshooting

**"ModuleNotFoundError: No module named 'anthropic'"**
→ Run `pip install anthropic`

**"ModuleNotFoundError: No module named 'docx'"**
→ Run `pip install python-docx` (note: it's `python-docx`, not `docx`)

**"ANTHROPIC_API_KEY not set"**
→ Make sure your `.env` file is in the same folder as `review_agent.py`, or set the environment variable

**"Could not parse Claude's response as JSON"**
→ This occasionally happens. Just run the script again — Claude's output can vary slightly between runs.

**Tracked changes not showing in Word?**
→ In Microsoft Word, go to Review → Tracking → make sure "All Markup" is selected

## Next Steps

Once you're comfortable with this agent, you could:
- Add batch processing to review multiple documents at once
- Create a web interface using Flask or Streamlit
- Add support for style guide enforcement
- Integrate with your file management workflow
- Use the Claude Agent SDK for more complex multi-step agents
