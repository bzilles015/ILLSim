"""Shared bits for the two PDF guides: styling, number formatting, results loader, HTML -> PDF."""
import json, os, subprocess, html, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DOCS = os.path.join(ROOT, 'docs')
R = json.load(open(os.path.join(DOCS, 'results.json'), encoding='utf-8-sig'))

def m(v, d=1):            # money in millions or thousands, e.g. $47.8M, $410K
    a = abs(v)
    if a >= 1e6: return f"${v/1e6:,.{d}f}M"
    if a >= 1e3: return f"${v/1e3:,.0f}K"
    return f"${v:,.0f}"
def n(v, d=0): return f"{v:,.{d}f}"
def pc(v, d=0): return f"{v*100:.{d}f}%"

CSS = """
@page { size: A4; margin: 16mm 15mm 18mm 15mm; @bottom-center { content: counter(page); font: 9pt 'Segoe UI'; color:#6b7280 } }
* { box-sizing: border-box }
body { font: 10.3pt/1.5 'Segoe UI', Arial, sans-serif; color:#111827; }
h1 { font-size: 25pt; color:#0f2a4a; margin: 0 0 4px; }
h2 { font-size: 15.5pt; color:#1f3864; border-bottom: 2px solid #2563eb; padding-bottom: 3px; margin: 26px 0 10px; page-break-after: avoid; }
h3 { font-size: 11.8pt; color:#1d4ed8; margin: 16px 0 5px; page-break-after: avoid; }
p { margin: 6px 0; } ul, ol { margin: 6px 0 6px 20px; padding: 0; } li { margin: 2px 0; }
.cover { height: 250mm; display:flex; flex-direction:column; justify-content:center; }
.cover .sub { font-size: 14pt; color:#4b5563; margin-top:6px }
.cover .meta { margin-top: 40px; color:#6b7280; font-size: 10pt }
.band { background: linear-gradient(135deg,#0f172a,#2563eb); color:#fff; padding: 34px 30px; border-radius: 14px; }
.band h1 { color:#fff } .band .sub { color:#cfe0ff }
.pb { page-break-before: always } .nb { page-break-inside: avoid }
table { border-collapse: collapse; width:100%; margin: 8px 0; font-size: 9.4pt; page-break-inside: avoid }
th { background:#1f3864; color:#fff; text-align:left; padding:5px 7px; font-weight:600 }
td { border-bottom: 1px solid #e5e7eb; padding:5px 7px; vertical-align: top }
tr:nth-child(even) td { background:#f8fafc }
td.num, th.num { text-align:right; font-variant-numeric: tabular-nums }
code, .kbd { font-family: Consolas, monospace; background:#eef2ff; padding: 0 4px; border-radius:3px; font-size: 9.4pt }
.kbd { border:1px solid #c7d2fe; background:#f5f7ff }
.note { background:#eff6ff; border-left: 4px solid #2563eb; padding: 8px 12px; margin: 10px 0; border-radius: 0 6px 6px 0; page-break-inside: avoid }
.warn { background:#fff7ed; border-left: 4px solid #f59e0b; padding: 8px 12px; margin: 10px 0; border-radius: 0 6px 6px 0; page-break-inside: avoid }
.say { background:#f0fdf4; border-left: 4px solid #22c55e; padding: 8px 12px; margin: 10px 0; border-radius: 0 6px 6px 0; font-style: italic; page-break-inside: avoid }
figure { margin: 10px 0; text-align:center; page-break-inside: avoid } figure img { max-width: 100%; border: 1px solid #e5e7eb; border-radius: 6px }
figcaption { font-size: 8.8pt; color:#6b7280; margin-top: 3px }
.two { display:flex; gap: 12px } .two > * { flex:1 } .two img { max-width:100% }
.step { counter-increment: s; margin: 7px 0 7px 0; padding-left: 34px; position: relative } .step:before { content: counter(s); position:absolute; left:0; top:0; width:24px; height:24px; background:#2563eb; color:#fff; border-radius:50%; text-align:center; line-height:24px; font-weight:700; font-size:10pt }
.steps { counter-reset: s }
.toc li { margin: 3px 0 } .small { font-size: 9pt; color:#4b5563 }
"""

def page(title, body):
    return f"<!DOCTYPE html><html><head><meta charset='utf-8'><title>{html.escape(title)}</title><style>{CSS}</style></head><body>{body}</body></html>"

def fig(src, cap, w=None):
    st = f" style='width:{w}'" if w else ""
    return f"<figure><img src='{src}'{st}><figcaption>{cap}</figcaption></figure>"

def to_pdf(html_path, pdf_path):
    edge = r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"
    url = 'file:///' + html_path.replace(chr(92), '/')
    subprocess.run([edge, '--headless=new', '--disable-gpu', '--no-pdf-header-footer', f'--print-to-pdf={pdf_path}', url],
                   check=True, capture_output=True, timeout=180)
