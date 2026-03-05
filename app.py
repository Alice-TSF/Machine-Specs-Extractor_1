import os
import re, io, tempfile
from pathlib import Path
from dataclasses import dataclass
import pdfplumber
import pandas as pd
import gradio as gr
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

@dataclass
class Word:
    text: str
    bbox: list
    page: int

def read_pdf(filepath):
    pages_data = []
    with pdfplumber.open(filepath) as pdf:
        for num, page in enumerate(pdf.pages):
            pw, ph = page.width, page.height
            words = []
            for w in page.extract_words(x_tolerance=3, y_tolerance=3):
                words.append(Word(
                    text=w["text"],
                    bbox=[
                        int(w["x0"]     / pw * 1000),
                        int(w["top"]    / ph * 1000),
                        int(w["x1"]     / pw * 1000),
                        int(w["bottom"] / ph * 1000),
                    ],
                    page=num
                ))
            pages_data.append(words)
    return pages_data

SPEC_KEYS = [
    "Voltage", "Max. voltage", "Min. voltage", "Max voltage",
    "Power", "Max. power", "Wattage", "Current", "Frequency",
    "Power supply", "Power consumption",
    "Tube voltage", "Tube power", "Tube type", "Tube kVp",
    "Detail detectability", "Voxel resolution",
    "Inspection area", "Sample size", "Sample weight",
    "Magnification", "Max. magnification",
    "Field of view", "FOV",
    "Detector", "Sensor", "Pixel resolution", "Pixel pitch",
    "Pixel count", "Frame rate", "Active area",
    "Speed", "Max. speed", "Accuracy", "Repeatability",
    "Resolution", "Torque", "Force", "Pressure", "Flow rate",
    "Weight", "Dimensions", "Footprint", "Height", "Width", "Depth",
    "Temperature", "Operating temperature", "Humidity",
    "Cleanroom", "IP rating",
    "Interface", "Communication", "Input", "Output",
    "Throughput", "X-ray safety", "Certification",
]

def extract_specs(pages_data):
    full_text = "\n".join(
        " ".join(w.text for w in page)
        for page in pages_data
    )
    result = {}
    for key in SPEC_KEYS:
        pattern = re.compile(
            re.escape(key) + r"[\s:/*]+([^\n]{3,80})",
            re.IGNORECASE
        )
        m = pattern.search(full_text)
        if m:
            val = m.group(1).strip().rstrip(".,;")
            if val and key.lower() not in {k.lower() for k in result}:
                result[key] = val
    line_pattern = re.compile(
        r"^([A-Z][\w\s./]+?)\s{2,}([\w][^\n]{2,60})$",
        re.MULTILINE
    )
    for m in line_pattern.finditer(full_text):
        key = m.group(1).strip()
        val = m.group(2).strip()
        if len(key.split()) <= 6 and len(key) > 3:
            if key.lower() not in {k.lower() for k in result}:
                result[key] = val
    return result

CATEGORIES = [
    ("Power & Electrical", ["voltage","power","watt","current","frequency","supply","consumption"]),
    ("X-ray / Imaging",    ["tube","detector","pixel","magnif","voxel","field of view","fov",
                             "detectability","inspection","sample","frame rate","active area"]),
    ("Resolution",         ["resolution","accuracy","repeatability","pitch"]),
    ("Physical",           ["weight","dimension","footprint","height","width","depth","size"]),
    ("Performance",        ["speed","throughput","torque","force","pressure","flow"]),
    ("Environment",        ["temperature","humidity","cleanroom","ip rating"]),
    ("Interface",          ["interface","communication","connectivity","input","output"]),
    ("Safety",             ["safety","certification","compliance"]),
]

def categorise(key):
    low = key.lower()
    for cat, kws in CATEGORIES:
        if any(kw in low for kw in kws):
            return cat
    return "General"

def build_table(spec_map):
    all_keys, seen = [], set()
    for specs in spec_map.values():
        for k in specs:
            if k.lower() not in seen:
                all_keys.append(k)
                seen.add(k.lower())
    data = {
        "Category":      [categorise(k) for k in all_keys],
        "Specification": all_keys,
    }
    for name, specs in spec_map.items():
        lookup = {k.lower(): v for k, v in specs.items()}
        data[name] = [lookup.get(k.lower(), "---") for k in all_keys]
    df = pd.DataFrame(data)
    df = df.sort_values(["Category", "Specification"]).reset_index(drop=True)
    return df

def df_to_html(df):
    models = [c for c in df.columns if c not in ("Category", "Specification")]
    if not models:
        return "<p style='color:red'>No specs found.</p>"
    hdr  = "".join(f"<th>{m}</th>" for m in models)
    rows = ""
    cur_cat = None
    for _, row in df.iterrows():
        cat = row["Category"]
        if cat != cur_cat:
            cur_cat = cat
            rows += (
                f"<tr><td colspan='{len(models)+1}' style='"
                f"background:#e9f0fb;font-weight:700;color:#0d6efd;"
                f"font-size:11px;text-transform:uppercase;letter-spacing:.8px;"
                f"padding:6px 14px;border-top:2px solid #0d6efd'>"
                f"{cat}</td></tr>"
            )
        cells = "".join(
            "<td style='color:#bbb;text-align:center'>---</td>"
            if str(row[m]) == "---" else f"<td>{row[m]}</td>"
            for m in models
        )
        rows += f"<tr><td class='k'>{row['Specification']}</td>{cells}</tr>"
    return (
        "<style>"
        ".t{border-collapse:collapse;width:100%;font-family:Segoe UI,sans-serif;font-size:13px}"
        ".t th{background:#1e2d40;color:white;padding:10px 14px;text-align:left;white-space:nowrap}"
        ".t td{padding:8px 14px;border-bottom:1px solid #eee;vertical-align:top}"
        ".t tr:hover td{background:#dbeafe}"
        ".t td.k{font-weight:600;color:#1e2d40;min-width:180px;max-width:240px}"
        "</style>"
        f"<table class='t'>"
        f"<thead><tr><th>Specification</th>{hdr}</tr></thead>"
        f"<tbody>{rows}</tbody></table>"
    )

def df_to_excel_bytes(df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Spec Comparison")
        ws = writer.book["Spec Comparison"]
        fill = PatternFill("solid", fgColor="1E2D40")
        for cell in ws[1]:
            cell.fill = fill
            cell.font = Font(color="FFFFFF", bold=True)
            cell.alignment = Alignment(wrap_text=True, horizontal="center")
        ws.column_dimensions["A"].width = 18
        ws.column_dimensions["B"].width = 32
        for i in range(len(df.columns) - 2):
            ws.column_dimensions[get_column_letter(i + 3)].width = 30
        cat_fill = PatternFill("solid", fgColor="E9F0FB")
        cur_cat  = None
        for row_idx, (_, row) in enumerate(df.iterrows(), start=2):
            if row["Category"] != cur_cat:
                cur_cat = row["Category"]
                for cell in ws[row_idx]:
                    cell.fill = cat_fill
                    cell.font = Font(bold=True, color="0D6EFD", size=9)
    return buf.getvalue()

spec_store = {}

def process_files(files, progress=gr.Progress()):
    global spec_store
    if not files:
        return (
            "<p style='color:#ef4444;padding:16px'>Please upload at least one PDF!</p>",
            None,
            "No files uploaded."
        )
    log = []
    for i, f in enumerate(files):
        path = f.name if hasattr(f, "name") else str(f)
        name = Path(path).stem[:40]
        progress((i + 1) / len(files), desc=f"Reading {name}...")
        try:
            pages = read_pdf(path)
            word_count = sum(len(p) for p in pages)
            log.append(f'Read "{name}" ({len(pages)} pages, {word_count} words)')
            specs = extract_specs(pages)
            spec_store[name] = specs
            log.append(f"  -> Found {len(specs)} specs")
        except Exception as e:
            log.append(f"  ERROR on {name}: {e}")
    if not spec_store:
        return (
            "<p style='color:#ef4444;padding:16px'>Could not extract any specs.</p>",
            None,
            "\n".join(log)
        )
    df    = build_table(spec_store)
    table = df_to_html(df)
    xls   = df_to_excel_bytes(df)
    tmp   = tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx", prefix="specs_")
    tmp.write(xls)
    tmp.close()
    log.append(f"\nDone! {len(df)} specs x {len(spec_store)} file(s)")
    return table, tmp.name, "\n".join(log)

def clear_all():
    global spec_store
    spec_store = {}
    return (
        "<p style='color:#94a3b8;padding:20px'>Cleared! Upload new PDFs to start again.</p>",
        None,
        "Cleared."
    )

with gr.Blocks(
    title="Machine Spec Extractor",
    theme=gr.themes.Soft(primary_hue="blue"),
    css="""
        #hdr { text-align:center; padding:28px 0 12px }
        #hdr h1 { font-size:2rem; color:#1e2d40; margin:0 }
        #hdr p  { color:#64748b; margin:8px 0 0 }
        .tip { background:#f0f7ff; border-radius:8px;
               padding:12px 18px; font-size:13px; margin-bottom:6px }
        footer { display:none !important }
    """
) as demo:
    gr.HTML("""
        <div id="hdr">
          <h1>Machine Spec Extractor</h1>
          <p>Upload PDF brochures and compare machine specs side by side</p>
        </div>""")
    gr.HTML("""
        <div class="tip">
          How to use:
          1) Upload your PDF files |
          2) Click Extract Specs |
          3) View the table |
          4) Download Excel
        </div>""")
    with gr.Row():
        with gr.Column(scale=2):
            upload = gr.File(
                label="Upload PDF Brochures / Datasheets",
                file_count="multiple",
                file_types=[".pdf"],
            )
        with gr.Column(scale=1):
            btn_extract = gr.Button("Extract Specs", variant="primary",   size="lg")
            btn_clear   = gr.Button("Clear All",     variant="secondary", size="sm")
            log_box = gr.Textbox(
                label="Status",
                value="Upload PDFs and click Extract Specs!",
                lines=7, interactive=False,
            )
    dl_file = gr.File(label="Download Excel File")
    gr.HTML('<hr style="margin:16px 0">')
    gr.HTML('<h3 style="color:#1e2d40;margin:0 0 12px">Comparison Table</h3>')
    table_html = gr.HTML(
        "<p style='color:#94a3b8;padding:20px'>Your table will appear here.</p>"
    )
    btn_extract.click(
        fn=process_files,
        inputs=[upload],
        outputs=[table_html, dl_file, log_box],
    )
    btn_clear.click(
        fn=clear_all,
        outputs=[table_html, dl_file, log_box],
    )

demo.launch(server_name="0.0.0.0", server_port=int(os.environ.get("PORT", 7860)))