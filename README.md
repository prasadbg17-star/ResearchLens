# ResearchLens

**Compare a finding across papers and check each number against the original page.**

ResearchLens generates a local reading workspace from one or more research PDFs. Search within the report, inspect rendered pages, compare measurements and take evidence into a literature review. No account, API key or external AI service is required.

## A two-minute experiment

Download the [source ZIP](https://github.com/prasadbg17-star/ResearchLens/archive/refs/heads/main.zip), extract it and open a terminal in the extracted folder. Use Python 3.11 or 3.12. On Windows you can substitute `py` for `python`.

~~~sh
python -m venv .venv
~~~

Activate with `.venv\Scripts\activate.bat` in Windows Command Prompt or `source .venv/bin/activate` in macOS or Linux. Then run the following.

~~~sh
python -m pip install -r requirements.txt
python researchlens.py --demo
~~~

The example uses **two synthetic dye studies**. Select **Measurements**, search for **520 nm**, then clear the search and compare the mean absorbances on page 2. They should read **0.421** and **0.436**. Switch to **Review flags** to locate an intentionally impossible p-value in study B. Open **Tables** to compare the original table entries.

## Read your own papers

~~~sh
python researchlens.py
python researchlens.py "study one.pdf" "study two.pdf" --output reviews
~~~

The first command opens a multi-file picker on systems with Tk. The second accepts file paths directly. For a server or a computer without a graphical desktop add `--no-open`. Open the generated **index.html** in your browser. No local web server is needed.

| Output | What it contains |
| --- | --- |
| index.html and PNG files | Search, page navigation, original page previews, categories and ruled tables |
| evidence.xlsx | Excerpts, PDF page numbers, flags, table cells and file hashes |
| reading-notes.docx | Up to three excerpts per category per paper |
| Print / PDF | Print the currently displayed results, including any active filters |

**Keep the entire generated folder together.** It includes full page images and extracted content. Keep confidential or copyrighted papers and reports private. Run on trusted local PDFs. Each run creates a separate folder. Duplicate file contents within a run are skipped.

## What the evidence means

- Highlights rank measured values, limitations, methods and other text using simple rules. They are excerpts with normalized whitespace. The first three matches are shown per paper in this view.
- Review flags check p-value bounds and potential rounding to zero. They cannot validate a study's statistics. DOI strings are candidates only. No online lookup is performed.
- The page index starts at 1 and can differ from printed journal numbering. Complex columns, symbols and scanned PDFs may yield incomplete text. Image-only pages remain visible without OCR.
- Ruled tables work best. Figures remain visible in context. Automatic curve digitization and equation interpretation are outside this release.
- The app processes documents locally. Large papers can use considerable memory and disk space. Start with a small set. Excel cells are limited to 32,767 characters.

## Tests and contributions

Run `python -m unittest -v` from this folder. The tests build their own documents and check table values, page references, duplicate inputs, missing text, p-value flags and safe handling of formula-like text.

To report a problem, share a minimal synthetic example, expected result, actual output and Python version. Please avoid uploading private papers. Contributions improving reading order, accessibility and non-English text are welcome.

[MIT licence](LICENSE)
