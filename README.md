# 📋 LinkedIn Hiring Post Extractor

Automatically extracts structured hiring data from LinkedIn job post screenshots using a local AI vision model (LLaVA via Ollama) and saves everything to a beautifully formatted Excel spreadsheet.

---

## ✨ Features

- 🤖 **AI-powered extraction** — uses LLaVA (local vision model) to read and understand screenshots
- 📊 **Clean Excel output** — colour-coded columns, frozen header, auto-filter, alternating rows
- 🔁 **Append mode** — run again with new screenshots and data is added below existing rows (never overwritten)
- 📌 **One row per position** — if a post lists 5 jobs, you get 5 rows
- 🧹 **Auto data cleaning** — strips markdown links, brackets from emails/phones
- 🏷️ **13 structured columns** — see full list below

---

## 📁 Project Structure

```
extracter/
├── images/              ← Put all your screenshots here
├── extract.py           ← Main extraction script
├── reformat_excel.py    ← Cleans & reformats existing Excel file
├── requirements.txt     ← Python dependencies
├── hiring_data.xlsx     ← Output file (auto-created)
└── README.md            ← This file
```

---

## ⚙️ Prerequisites

### 1. Python 3.9+
Make sure Python 3 is installed:
```bash
python3 --version
```

### 2. Ollama + LLaVA
- Download and install Ollama from [https://ollama.com](https://ollama.com)
- Pull the LLaVA vision model (one-time download, ~4 GB):
```bash
ollama run llava
```
- Type `/bye` to exit the interactive prompt once it finishes downloading
- **Keep the Ollama app running** in the background whenever you use this tool

---

## 🚀 Setup (First Time Only)

```bash
# 1. Navigate to the project folder
cd /Users/pratiksharma/personal/extracter

# 2. Create a Python virtual environment
python3 -m venv venv

# 3. Activate it
source venv/bin/activate

# 4. Install dependencies
pip install -r requirements.txt
```

---

## 📸 How to Use

### Step 1 — Add Screenshots
Copy all your LinkedIn hiring post screenshots into the `images/` folder:
```
extracter/images/Screenshot 2026-04-23.png
extracter/images/Screenshot 2026-04-25.png
...
```
Supported formats: `.png`, `.jpg`, `.jpeg`, `.webp`

### Step 2 — Make sure Ollama is running
Open the Ollama app on your Mac. You should see it in your menu bar.

### Step 3 — Run the extractor
```bash
cd /Users/pratiksharma/personal/extracter
source venv/bin/activate
python extract.py
```

You will see live progress in the terminal:
```
============================================================
  LinkedIn Hiring Data Extractor
  Model  : llava
  Images : 20
  Output : hiring_data.xlsx  [CREATE new]
============================================================

[1/20] Processing: Screenshot 2026-04-23.png ... ✓  (2 position(s) found)
[2/20] Processing: Screenshot 2026-04-25.png ... ✓  (1 position(s) found)
[3/20] Processing: Screenshot 2026-04-26.png ... ✗  JSON parse error
...

============================================================
  Extracted : 35 total rows from 20 images
============================================================

Saved → hiring_data.xlsx
```

### Step 4 — Open the Excel file
Open `hiring_data.xlsx` in Microsoft Excel or Apple Numbers.

---

## 🔁 Adding More Screenshots Later

1. Drop new screenshots into the `images/` folder
2. Run the extractor again — it will **append** new rows below the existing data:
```bash
source venv/bin/activate
python extract.py
```

The terminal will confirm the mode:
```
Output : hiring_data.xlsx  [APPEND to existing]
```

> ⚠️ Make sure `hiring_data.xlsx` is **closed** in Excel/Numbers before running, otherwise the file will be locked and saving will fail.

---

## 🧹 Reformatting / Cleaning the Excel File

If the Excel file looks messy (e.g. after importing old data), run the reformatter:
```bash
source venv/bin/activate
python reformat_excel.py
```

This will:
- Strip markdown-formatted email links → plain `email@example.com`
- Remove brackets `()`, `[]`, `<>` from emails and phone numbers
- Add any missing columns
- Reorder columns into the correct order
- Re-apply all formatting (colours, borders, widths, freeze pane, etc.)

---

## 📊 Excel Columns Explained

| Column | Description |
|---|---|
| **Company Name** | The hiring company/organisation |
| **Poster Name** | The LinkedIn user who posted |
| **Position** | Exact job title being hired for |
| **Required Experience** | e.g. "2–4 years", "Fresher" |
| **Hiring Location** | City, state, or "Remote" / "Hybrid" |
| **Budget / Salary** | CTC, salary range, stipend if mentioned |
| **HR Name** | Recruiter or contact person's name |
| **HR Email** | Any email address for applications |
| **HR Phone** | WhatsApp or call number |
| **Skills Required** | Comma-separated list of skills/tools |
| **Company Info** | Industry, size, website, type |
| **Other Useful Info** | Work mode, deadlines, any extra info |
| **Source File** | Screenshot filename this row came from |

### Column Colour Guide (in Excel)
- 🟦 **Dark navy** — general info columns
- 🟩 **Dark green** — HR contact columns (HR Name, HR Email, HR Phone)
- 🟨 **Dark gold** — Budget / Salary column

---

## ❗ Troubleshooting

### "could not connect to ollama server"
Ollama is not running. Open the Ollama app from your Applications folder.

### "No images found in 'images' folder"
Make sure your screenshots are inside `extracter/images/` and are `.png`/`.jpg` files.

### JSON parse error for some images
LLaVA occasionally returns malformed JSON. The script will skip that image and continue. Try running `reformat_excel.py` afterwards to clean up any partial data.

### Excel file locked / can't save
Close `hiring_data.xlsx` in Excel or Numbers before running the scripts.

### LLaVA is slow
LLaVA runs locally on your CPU/GPU. Expect ~30–90 seconds per image depending on your Mac's chip. Apple Silicon (M1/M2/M3) will be significantly faster than Intel Macs.

---

## 🛠️ Configuration

To change settings, open `extract.py` and edit the top section:

```python
IMAGE_DIR    = "images"          # Folder containing screenshots
EXCEL_OUTPUT = "hiring_data.xlsx"  # Output file name
MODEL_NAME   = "llava"           # Ollama model to use
```

To use a different model (e.g. `llama3.2-vision`):
```bash
ollama run llama3.2-vision
```
Then change `MODEL_NAME = "llama3.2-vision"` in `extract.py`.

---

## 📦 Dependencies

| Package | Purpose |
|---|---|
| `ollama` | Connects to local Ollama AI server |
| `pandas` | Structures data into tables |
| `openpyxl` | Reads/writes Excel files with formatting |


cd /Users/pratiksharma/personal/extracter
source venv/bin/activate
rm -f hiring_data.xlsx
python extract.py


python reformat_excel.py
