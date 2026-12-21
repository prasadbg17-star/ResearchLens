"""ResearchLens • offline, page-linked literature review."""
import argparse
import hashlib
import json
import re
import webbrowser
from pathlib import Path
from tempfile import mkdtemp

import pdfplumber
from docx import Document
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

DOI = re.compile(r"\b10\.\d{4,9}/[-._;()/:A-Z0-9]+", re.I)
PVAL = re.compile(r"\bp\s*(<=|>=|[=<>≤≥])\s*([+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?)", re.I)
NUMBER = re.compile(r"\d\s*(?:%|mg|µg|nm|mm|ml|mol|°|±|ppm|min|kg|mM|g/L)|\b(?:SD|CI|R²)\b", re.I)


def clean(s):
    return re.sub(r"[\x00-\x08\x0b-\x1f\x7f]", "", s or "").strip()


def classify(sentence):
    flags = []
    for op, val in PVAL.findall(sentence):
        p = float(val)
        if not 0 <= p <= 1 or (op == "<" and p == 0) or (op == ">" and p == 1):
            flags.append("Check p-value bounds")
        elif op == "=" and p == 0:
            flags.append("Check rounding of p = 0")
    if re.search(r"\b(?:limit\w*|bias|uncertain\w*|caution|small sample|further work)\b", sentence, re.I):
        tag = "Limitations"
    elif NUMBER.search(sentence) or PVAL.search(sentence):
        tag = "Measurements"
    elif re.search(r"\b(?:method\w*|prepared|measured|protocol|instrument|randomized|collected)\b", sentence, re.I):
        tag = "Methods"
    else:
        tag = "Text"
    return tag, sorted(set(flags))


def extract(paths, folder):
    papers = []
    seen = set()
    for path in paths:
        with path.open("rb") as source:
            digest = hashlib.file_digest(source, "sha256").hexdigest()
        if digest in seen:
            continue
        seen.add(digest)
        paper = dict(name=clean(path.name), id=digest, pages=[], tables=[], records=[])
        with pdfplumber.open(path) as pdf:
            for index, page in enumerate(pdf.pages, 1):
                image = f"paper-{len(papers)+1}-p{index}.png"
                page.to_image(width=1080).save(folder/image, format="PNG")
                text = clean(page.extract_text())
                paper["pages"].append(dict(image=image, text=text))
                for line in re.split(r"(?<=[.!?])\s+(?=[A-Z0-9])|\n\s*\n", text):
                    line = " ".join(line.split())
                    if not line:
                        continue
                    tag, flags = classify(line)
                    identifiers = list(dict.fromkeys(x.rstrip(".,;") for x in DOI.findall(line)))
                    paper["records"].append(dict(page=index, text=line, tag=tag,
                                                 flags=flags, doi=identifiers))
                for grid in page.extract_tables():
                    paper["tables"].append(dict(page=index, rows=[
                        [clean(cell) for cell in row] for row in grid]))
                page.close()
        if not paper["pages"]:
            raise ValueError(f"No pages found in {path.name}")
        papers.append(paper)
    return papers


def export(papers, folder):
    book = Workbook()
    book.remove(book.active)
    evidence = book.create_sheet("Evidence")
    tables = book.create_sheet("Table cells")
    sources = book.create_sheet("Sources")
    evidence.append(["Paper", "PDF page", "Category", "Excerpt", "Review", "DOI candidates"])
    tables.append(["Paper", "PDF page", "Table", "Row", "Column", "Cell"])
    sources.append(["Paper", "SHA-256", "Pages", "Pages without text"])
    doc = Document()
    doc.add_heading("ResearchLens | Reading notes", 0)
    doc.add_paragraph("Selected extracts from each paper. Verify wording, units and context on the cited PDF pages.")
    for paper in papers:
        name = paper["name"]
        pages = paper["pages"]
        missing = [str(i) for i, p in enumerate(pages, 1) if not p["text"]]
        sources.append([name, paper["id"], len(pages), ", ".join(missing)])
        doc.add_heading(name, 1)
        if missing:
            doc.add_paragraph("No extractable text on pages " + ", ".join(missing))
        for r in paper["records"]:
            evidence.append([name, r["page"], r["tag"], r["text"],
                             ", ".join(r["flags"]), ", ".join(r["doi"])])
        for category in ("Measurements", "Methods", "Limitations", "Text"):
            selection = [r for r in paper["records"] if r["tag"] == category][:3]
            if selection:
                doc.add_heading(category, 2)
                for r in selection:
                    doc.add_paragraph(f"p. {r['page']}  •  {r['text']}", "List Bullet")
        for i, table in enumerate(paper["tables"], 1):
            for j, row in enumerate(table["rows"], 1):
                for k, value in enumerate(row, 1):
                    tables.append([name, table["page"], i, j, k, value])
    for sheet in book:
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for i, cell in enumerate(sheet[1], 1):
            sheet.column_dimensions[get_column_letter(i)].width = 65 if cell.value in ("Excerpt", "SHA-256", "Cell") else 24
            cell.fill = PatternFill("solid", fgColor="173F48")
            cell.font = Font(color="FFFFFF", bold=True)
        for row in sheet.iter_rows():
            for cell in row:
                if isinstance(cell.value, str):
                    cell.data_type = "s"  # Keep formula-like PDF text literal.
    book.save(folder/"evidence.xlsx")
    doc.save(folder/"reading-notes.docx")
    payload = json.dumps(papers, ensure_ascii=False).replace("<", r"\u003c")
    (folder/"index.html").write_text(VIEW.replace("__PAPERS__", payload), encoding="utf-8")

VIEW = r"""<!doctype html><html lang="en"><meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src 'self' file:; style-src 'unsafe-inline'; script-src 'unsafe-inline'; base-uri 'none'">
<title>ResearchLens · Evidence desk</title>
<style>
*{box-sizing:border-box}body{margin:0;color:#15373d;background:#f3f5f1;font:15px/1.55 system-ui}
header,nav,.bar{display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap}
header{background:#133940;color:white;padding:17px 4%}header b{font-size:21px;letter-spacing:-.6px}header span{color:#a1e5ca}
a{color:inherit;text-decoration:none;border-bottom:1px solid #78c3ad}
main{width:93%;max-width:1560px;margin:24px auto}h1{font:normal 34px Georgia;margin:0}p{margin:7px 0}
nav{justify-content:start;margin:16px 0}button,select,input{font:inherit;padding:9px 12px;color:inherit;background:white;border:1px solid #cedad6;border-radius:8px;max-width:100%}
input{flex:1;min-width:150px}button,select{cursor:pointer}button:hover,button:focus,button.active{border-color:#147e70;background:#edf9f5}
.grid{display:grid;grid-template-columns:1fr 1.08fr;gap:20px;align-items:start}
article,aside{min-width:0}aside,.paper{background:white;border:1px solid #dce3dc;border-radius:14px;padding:16px}
.paper{margin-bottom:12px;overflow-wrap:anywhere}.paper b{font-size:17px}
aside{position:sticky;top:10px}#preview{max-height:68vh;overflow:auto;background:#eef1ef;margin-top:10px}img{display:block;width:100%}
small{color:#476561}em{font:600 12px system-ui;color:#a3441b}mark{background:#ffe597}
.hit{display:block;text-align:left;width:100%;margin:10px 0 0;line-height:1.52}.hit span{font-weight:650;color:#136959;font-size:13px}
#source{overflow-wrap:anywhere;max-height:68px;overflow:auto}pre{max-height:170px;overflow:auto;font-size:13px}
table{border-collapse:collapse;font-size:13px}td{padding:6px;border:1px solid #d8e5df}.scroll{overflow:auto}
@media(max-width:830px){.grid{display:block}aside{position:static}#preview{max-height:none}nav>*{width:100%}}
@media print{nav,header,aside,button:not(.hit){display:none}.grid{display:block}.hit{break-inside:avoid}body{background:white}}
</style>
<header><b>◉ Research<span>Lens</span></b><div class="bar"><a href="evidence.xlsx">Excel ↗</a><a href="reading-notes.docx">Word ↗</a><button style="color:#133940" onclick="window.print()">Print / PDF</button></div></header>
<main><div class="bar"><h1>Evidence desk</h1><small id="stats"></small></div>
<nav><input type="search" id="q" placeholder="Search excerpts across papers…" aria-label="Search excerpts">
<select id="paper" aria-label="Select paper"><option value="-1">All papers</option></select>
<select id="kind" aria-label="Select view"><option>Highlights</option><option>All excerpts</option><option>Measurements</option><option>Methods</option><option>Limitations</option><option>Review flags</option><option>DOI candidates</option><option>Tables</option></select></nav>
<div class="grid"><article><small id="count" aria-live="polite"></small><div id="cards"></div></article>
<aside id="viewer"><div class="bar"><button id="back">←</button><b id="page"></b><button id="next">→</button><button id="zoom">Zoom</button></div>
<p id="source"></p><div id="preview"><img id="pic" alt="Original PDF page rendering"></div>
<details><summary>Extracted page text</summary><pre id="raw"></pre></details><a href="#cards">Back to excerpts ↑</a></aside></div>
<small>Highlights show up to three matching excerpts per paper. Verify the source image before citing. Page numbers follow the PDF file.</small></main>
<script>
const papers=__PAPERS__;
const $=id=>document.getElementById(id), put=(id,value)=>$(id).textContent=value;
const esc=s=>String(s).replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;');
let current=0,num=1,limit=25;
function page(i,n,jump=false){
 current=i;const p=papers[i];num=Math.max(1,Math.min(n,p.pages.length));const item=p.pages[num-1];
 put('source',p.name);put('page','Page '+num+' / '+p.pages.length);
 $('pic').src=item.image;$('pic').alt=p.name+' page '+num;
 $('preview').scrollTop=0;$('preview').scrollLeft=0;
 put('raw',item.text||'No selectable text. OCR needed.');$('raw').style.whiteSpace='pre-wrap';
 $('back').disabled=num===1;$('next').disabled=num===p.pages.length;
 if(jump&&innerWidth<=830)$('viewer').scrollIntoView();
}
function render(){
 const q=$('q').value.trim().toLowerCase(),kind=$('kind').value,selected=+$('paper').value;
 let count=0,more=false,body='';
 papers.forEach((p,i)=>{
  if(selected!==-1&&selected!==i)return;
  const missing=p.pages.filter(x=>!x.text).length;
  let list=kind==='Tables'?p.tables.map(t=>({...t,text:t.rows.flat().join(' '),tag:'Table',flags:[],doi:[]})):p.records;
  list=list.filter(r=>r.text.toLowerCase().includes(q));
  if(kind==='Highlights')list=[...list].sort((a,b)=>rank(a)-rank(b)).slice(0,3);
  else if(kind==='Review flags')list=list.filter(r=>r.flags.length);
  else if(kind==='DOI candidates')list=list.filter(r=>r.doi.length);
  else if(!['All excerpts','Tables'].includes(kind))list=list.filter(r=>r.tag===kind);
  count+=list.length;more=more||list.length>limit;
  body+='<section class="paper"><div class="bar"><b>'+esc(p.name)+'</b><button onclick="page('+i+',1,true)">Read paper</button></div><small>'+p.pages.length+' pages · '+p.tables.length+' tables · '+list.length+' results</small>';
  if(missing)body+='<p><em>'+missing+' page(s) without text. Inspect the images or run OCR.</em></p>';
  for(const r of list.slice(0,limit)){
   const k=q?r.text.toLowerCase().indexOf(q):-1;
   const text=k<0?esc(r.text):esc(r.text.slice(0,k))+'<mark>'+esc(r.text.slice(k,k+q.length))+'</mark>'+esc(r.text.slice(k+q.length));
   body+='<button class="hit" onclick="page('+i+','+r.page+',true)"><span>PDF p. '+r.page+' · '+r.tag+'</span> <em>'+esc(r.flags.join(', '))+'</em><br>'+(r.rows?'View source page':text)+(r.doi.length?'<br><small>DOI candidate · '+esc(r.doi.join(', '))+'</small>':'')+'</button>';
   if(r.rows)body+='<div class="scroll"><table>'+r.rows.map(row=>'<tr>'+row.map(cell=>'<td>'+esc(cell)+'</td>').join('')+'</tr>').join('')+'</table></div>';
  }
  body+='</section>';
 });
 put('count',count?count+' results · Select an excerpt to inspect its page.':'No matches. Try All excerpts or another term.');
 $('cards').innerHTML=body+(more?'<button onclick="limit+=25;render()">Show more results</button>':'');
}
function rank(r){return ['Measurements','Limitations','Methods','Text'].indexOf(r.tag)}
papers.forEach((p,i)=>$('paper').add(new Option(p.name,i)));
put('stats',papers.length+' papers  /  '+papers.reduce((s,p)=>s+p.pages.length,0)+' pages  /  Local report');
$('q').oninput=$('kind').onchange=()=>{limit=25;render()};
$('paper').onchange=()=>{page(Math.max(0,+$('paper').value),1);limit=25;render()};
$('back').onclick=()=>page(current,num-1);$('next').onclick=()=>page(current,num+1);
$('zoom').onclick=()=>{$('pic').style.width=$('pic').style.width==='170%'?'100%':'170%'};
render();page(0,1);
</script></html>"""

def examples(folder):
    from reportlab.pdfgen.canvas import Canvas
    paths = []
    for code, value in (("A", "0.421"), ("B", "0.436")):
        path = folder/f"Demo-{code}.pdf"
        paths.append(path)
        pdf = Canvas(str(path), pagesize=(595, 842))
        for n in (1, 2):
            pdf.setFillColorRGB(.07, .24, .27)
            pdf.setFont("Helvetica-Bold", 12)
            pdf.drawString(52, 778, f"RESEARCHLENS    /    SYNTHETIC STUDY {code}    /    {n}")
            pdf.setFont("Times-Bold", 25)
            pdf.drawString(52, 710, "Absorbance of a model dye." if n == 1 else "Results and limitations.")
            pdf.setFont("Helvetica", 13)
            if n == 1:
                pdf.drawString(52, 660, "The instrument was calibrated against a solvent blank.")
                pdf.drawString(52, 633, "The sample was measured at 520 nm.")
            else:
                pdf.drawString(52, 660, f"Mean absorbance was {value} at 520 nm.")
                pdf.drawString(52, 633, "A small sample limits generalization.")
                pdf.drawString(52, 606, "Teaching example: p = 1.2." if code == "B" else "Repeatability was 2.1%.")
                pdf.grid([52, 242, 440], [470, 510, 550])
                for x, label, data in [(65, "Wavelength (nm)", "520"), (255, "Absorbance", value)]:
                    pdf.drawString(x, 525, label)
                    pdf.drawString(x, 485, data)
            pdf.drawString(52, 70, "Synthetic practice data only. No experimental claims.")
            pdf.showPage()
        pdf.save()
    return paths


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdfs", nargs="*", type=Path)
    parser.add_argument("--demo", action="store_true")
    parser.add_argument("--no-open", action="store_true")
    parser.add_argument("--output", type=Path, default=Path.cwd())
    args = parser.parse_args()
    paths = args.pdfs
    if args.demo and paths:
        parser.error("Run --demo separately from your own files.")
    if not paths and not args.demo:
        import tkinter as tk
        from tkinter.filedialog import askopenfilenames
        root = tk.Tk()
        root.withdraw()
        paths = [Path(p) for p in askopenfilenames(title="Choose research papers", filetypes=[("PDF", "*.pdf")])]
        root.destroy()
        if not paths:
            return
    args.output.mkdir(parents=True, exist_ok=True)
    folder = Path(mkdtemp(prefix="ResearchLens-", dir=args.output.resolve()))
    if args.demo:
        paths = examples(folder)
    try:
        papers = extract(paths, folder)
        export(papers, folder)
    except Exception as exc:
        parser.exit(1, f"Could not complete report. Check the PDFs and disk space. {exc}\nPartial files: {folder}\n")
    report = folder/"index.html"
    print(report)
    if not args.no_open:
        webbrowser.open(report.as_uri())


if __name__ == "__main__":
    main()
