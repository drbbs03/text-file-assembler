<meta name="google-site-verification" content="eDnI6ZZ2NzB_52iDGOYpclrW4zuivdDvznAGbDd6pXw" />
# Text File Assembler

**A tool born from a real pain point.**

I am not a professional developer. I am a user who got tired of manually merging 150 `.txt` files into one document. So I built a program to do it for me.

This project proves that **you don't need to know how to code to solve your own problems** — you just need to be stubborn enough to iterate until it works.

## 🎯 The Problem
I had 150 separate text files (`001.txt` to `150.txt`) plus a few files with meaningful names. Merging them by hand was hours of mechanical work.

## 🛠 What It Does
- Merges `.txt` files in numerical order (`001`, `002`, ...).
- Asks where to insert non-numerical files (beginning or end).
- Filters out non-text files (PDF, DOC, etc.).
- **Exports to `.docx` and `.pdf`** with:
  - Each fragment starting on a new page.
  - Bold, centered headers for print-ready documents.
  - Automatic bold highlighting of questions (format: `1. Question text`).
  - Customizable font (12 popular fonts, default: Times New Roman).
  - Customizable font sizes (8–26 pt).
- Features drag & drop, file masks (`*.txt; 0*.txt`), and **three languages** (RU/UZ/EN).

## 📈 The Iteration Story (16 Versions)
I saved every version as a separate file. You can see the evolution in the `versions/` folder.

- `v1.0`: Basic merging.
- `v2.0`: Added settings, progress bar, sound notifications.
- `v3.0`: Introduced drag & drop and selective file picking.
- `v4.0`: Added `.docx`/`.pdf` export and localization.
- `v4.8`: Final version with **font selection** and **typography control**.

**This journey taught me:** how to break a big problem into small steps, how to communicate requirements clearly, and that **iterative improvement beats perfect planning**.

## 📦 How to Run
1. Install Python 3.
2. (Optional) Install dependencies:
   ```bash
   pip install tkinterdnd2 python-docx reportlab
   
