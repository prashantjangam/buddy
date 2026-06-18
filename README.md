# 🔍 KnowledgeBase Search — Chrome Extension

Search your Excel/JSON knowledge base files instantly from any browser tab.

## Features
- 📁 **Load Excel (.xlsx), JSON, and CSV** knowledge base files
- 🔍 **Smart search** with fuzzy matching and token scoring
- 🏷️ **Field mapping** — auto-detects Question/Answer/Category columns
- 🎨 **Dark UI** with animated results
- 📋 **Copy answers** with one click
- 🔖 **Filter by source file**
- ⚙️ Configurable max results, search fields, fuzzy matching

## Install in Chrome

1. Open Chrome and go to: `chrome://extensions/`
2. Enable **Developer Mode** (top right toggle)
3. Click **Load unpacked**
4. Select this folder (`knowledge-search-extension/`)
5. The extension appears in your toolbar 🎉

## Usage

### Step 1: Load your knowledge base
1. Click the extension icon
2. Go to the **Files** tab
3. Drag & drop or click to upload your `.xlsx`, `.json`, or `.csv` file
4. **Map the fields**: select which column is the "Question" and which is the "Answer"
5. Click **Import**

### Step 2: Search
1. Go to the **Search** tab
2. Type any question or keyword
3. Click matching results to expand the answer
4. Use **⎘ Copy** to copy the answer to clipboard

## File Formats Supported

### JSON
```json
[
  {
    "question": "What is our refund policy?",
    "answer": "Full refund within 30 days...",
    "category": "Policy",
    "keywords": "refund, return"
  }
]
```

### Excel / CSV
| Question | Answer | Category | Keywords |
|----------|--------|----------|----------|
| How to reset password? | Go to login... | Account | password |

The column names can be anything — the field mapping modal lets you choose which is which.

## Sample File
A sample `sample-knowledge-base.json` is included. Load it via the Files tab to test.

## Settings
- **Fuzzy Matching** — Finds results even with typos
- **Max Results** — 5 / 10 / 20 / 50 per search
- **Search Fields** — Search in questions, answers, or both
- **Auto-expand** — Show answers without clicking
- **Show Score** — Display relevance percentage
