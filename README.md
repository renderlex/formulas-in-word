# Formulas → Word

A program for recognizing mathematical formulas from images and inserting them into a Word document as **native formula objects** (not as pictures).

## How it works

```
Image → LaTeX (OCR) → MathML → OMML → Word (native formula)
```

1. **pix2tex** is a neural network that recognizes a formula from a photo and returns LaTeX code.
2. **latex2mathml** converts LaTeX to MathML.
3. **MML2OMML.XSL** is a Microsoft XSLT transformation that converts MathML to OMML (Office Math Markup Language).
4. **python-docx** inserts an OMML element as a native Word formula.

## Requirements

- **Python 3.10+**
- **Microsoft Office** (requires `MML2OMML.XSL` file, which comes with Office)
- Internet connection for first run (OCR model ~500 MB download)

## Installation

```powershell
# 1. Create a virtual environment (recommended)
python -m venv venv
.\venv\Scripts\Activate.ps1

# 2. Install dependencies
pip install -r requirements.txt

# 3. Install PyTorch (if not already installed)
# For CPU:
pip install torch torchvision --index-url https://download.pytorch.org/whl/cpu
# Or for CUDA (GPU): see https://pytorch.org/get-started/locally/
```

## Launch

```powershell
python formula_to_word.py
```

## Usage

1. Click **"Open Image"** and select a photo with the formula.
2. Click **"Recognize Formula"** — the program will recognize the LaTeX code.
3. Check / edit the LaTeX manually in the text field (if necessary).
4. Click **"LaTeX Preview"** to see how the formula looks.
5. Click **"Save to Word"** — the formula will be inserted as a native Word object.

### Batch mode

You can add several formulas to the list with the **"Add to List"** button, and then save them all together in one document using **"Save List to Word"**.

## Where to find MML2OMML.XSL

The program searches for this file automatically. Typical locations:

```
C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL
C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL
```

If the file is not found automatically, the program will prompt you to specify it manually via the **"Set XSL Path"** button.

## Project structure

```
formulas-in-word/
├── formula_to_word.py   # Main script (GUI + logic)
├── requirements.txt     # Python dependencies
└── README.md            # This file
```
