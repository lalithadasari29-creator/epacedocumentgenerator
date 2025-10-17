
from flask import Flask, render_template, request, send_from_directory, redirect, url_for, flash
from werkzeug.utils import secure_filename
import os
from datetime import datetime
from docx import Document
from docx.text.run import Run
from docx.oxml.shared import OxmlElement, qn

app = Flask(__name__)
app.secret_key = "change-me"
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
STATIC_OUT = os.path.join(BASE_DIR, "static", "output")
os.makedirs(STATIC_OUT, exist_ok=True)

# Template file names (tolerate either "MSA_ePace .docx" or "MSA_ePace.docx")
TEMPLATE_DIR = BASE_DIR
def detect_template(name_options):
    for name in name_options:
        path = os.path.join(TEMPLATE_DIR, name)
        if os.path.exists(path):
            return path
    return None

MSA_TEMPLATE = detect_template(["MSA_ePace .docx", "MSA_ePace.docx", "MSA_EPACE.docx", "MSA_ePace.docx"])
WO_TEMPLATE  = detect_template(["WO_ePace.docx", "WO_EPACE.docx"])

def append_text_after_label_in_paragraph(paragraph, label, value):
    """Append value after a label like 'Candidate:' without disturbing formatting.
       If label exists and no value is present after it, we add a space + value as a new run.
    """
    text = "".join(run.text for run in paragraph.runs)
    if label in text:
        # Check if there's already text after the label (non-space)
        after = text.split(label, 1)[1]
        if after.strip() == "":  # only spaces or empty
            # Find the last run that contains the end of the label
            cumulative = ""
            idx = -1
            pos_end = text.index(label) + len(label)
            for i, run in enumerate(paragraph.runs):
                cumulative += run.text
                if len(cumulative) >= pos_end:
                    idx = i
                    break
            # Add a new run with a leading space + value
            new_run = paragraph.add_run(" " + value)
            # Try to mimic the style of the last run
            if idx >= 0:
                try:
                    new_run.font.name = paragraph.runs[idx].font.name
                    new_run.font.size = paragraph.runs[idx].font.size
                    new_run.bold = paragraph.runs[idx].bold
                    new_run.italic = paragraph.runs[idx].italic
                    new_run.underline = paragraph.runs[idx].underline
                except Exception:
                    pass
            return True
    return False

def replace_exact_text_in_runs(container, target, replacement):
    """Replace exact target text occurrences within runs (case-sensitive).
       This preserves run-level formatting by only altering run.text when a full match or substring occurs.
    """
    changed = False
    for p in container.paragraphs:
        for run in p.runs:
            if target in run.text:
                run.text = run.text.replace(target, replacement)
                changed = True
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                # recurse into cell
                if replace_exact_text_in_runs(cell, target, replacement):
                    changed = True
    return changed

def set_value_after_label(container, label, value):
    """Find paragraphs/cells with 'Label:' and append value after colon if blank."""
    changed = False
    for p in container.paragraphs:
        if append_text_after_label_in_paragraph(p, label, value):
            changed = True
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                if set_value_after_label(cell, label, value):
                    changed = True
    return changed

def save_pdf_if_possible(docx_path, pdf_path):
    """Try to export to PDF using docx2pdf on Windows/macOS with Word; otherwise skip gracefully."""
    try:
        from docx2pdf import convert
        convert(docx_path, pdf_path)
        return True, None
    except Exception as e:
        return False, str(e)

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/generate_msa", methods=["POST"])
def generate_msa():
    # Collect form data (stateless; no DB)
    vendor_name = request.form.get("vendor_name","").strip()
    address = request.form.get("address","").strip()
    sa_name = request.form.get("sa_name","").strip()
    sa_email = request.form.get("sa_email","").strip()
    contact_number = request.form.get("contact_number","").strip()
    sa_title = request.form.get("sa_title","").strip()
    federal_tax_id = request.form.get("federal_tax_id","").strip()
    other_party = request.form.get("other_party","").strip()

    if not MSA_TEMPLATE or not os.path.exists(MSA_TEMPLATE):
        flash("MSA template not found. Please ensure the file exists in the app folder.", "error")
        return redirect(url_for("index"))

    doc = Document(MSA_TEMPLATE)

    # Set values after labels
    set_value_after_label(doc, "Vendor Name:", vendor_name)
    set_value_after_label(doc, "Address:", address)
    set_value_after_label(doc, "Signing Authority Name:", sa_name)
    set_value_after_label(doc, "Signing Authority email:", sa_email)
    set_value_after_label(doc, "Contact Number:", contact_number)
    set_value_after_label(doc, "Signing Authority Title:", sa_title)
    set_value_after_label(doc, "Federal Tax ID #:", federal_tax_id)

    # Replace literal "Other Party Company name" anywhere
    replace_exact_text_in_runs(doc, "Other Party Company name", other_party)
    replace_exact_text_in_runs(doc, "Other party company name", other_party)

    # File names
    safe_vendor = secure_filename(vendor_name) or "Vendor"
    out_docx = os.path.join(STATIC_OUT, f"MSA_{safe_vendor}.docx")
    out_pdf  = os.path.join(STATIC_OUT, f"MSA_{safe_vendor}.pdf")
    doc.save(out_docx)

    # Try PDF export (best-effort)
    ok, err = save_pdf_if_possible(out_docx, out_pdf)
    if not ok:
        flash("DOCX generated. PDF export unavailable on this system. You can convert to PDF locally.", "warning")

    return redirect(url_for("download_page"))

@app.route("/generate_wo", methods=["POST"])
def generate_wo():
    candidate = request.form.get("candidate","").strip()
    client = request.form.get("client","").strip()
    start_date = request.form.get("start_date","").strip()
    from datetime import datetime

# Convert "2025-10-16" → "10/16/2025"
    try:
        if start_date:
            dt = datetime.strptime(start_date, "%Y-%m-%d")
            start_date = dt.strftime("%m/%d/%Y")  # US format MM/DD/YYYY
    except Exception as e:
        print(f"Date conversion failed: {e}")

    duration = request.form.get("duration","").strip()
    rate = request.form.get("rate","").strip()
    other_party = request.form.get("other_party_wo","").strip()

    if not WO_TEMPLATE or not os.path.exists(WO_TEMPLATE):
        flash("WO template not found. Please ensure the file exists in the app folder.", "error")
        return redirect(url_for("index"))

    doc = Document(WO_TEMPLATE)

    # Append values after labels (keeps layout)
    set_value_after_label(doc, "Candidate:", candidate)
    set_value_after_label(doc, "Client:", client)
    set_value_after_label(doc, "Start Date:", start_date)
    set_value_after_label(doc, "Duration of Work Schedule:", duration)

    

    # --- Robust fix: ensures rate appears right after $ ---
    for p in doc.paragraphs:
        full_text = "".join(run.text for run in p.runs)
        if "Rate of Payment" in full_text and "$" in full_text:
            new_text = full_text.replace("Rate of Payment: $/hour on Corp to Corp",
                                     f"Rate of Payment: ${rate}/hour on Corp to Corp")
            new_text = new_text.replace("Rate of Payment:$/hour on Corp to Corp",
                                     f"Rate of Payment: ${rate}/hour on Corp to Corp")
        # clear and rebuild paragraph
            for run in p.runs:
                run.text = ""
            p.add_run(new_text)

    # Also fix inside tables (if text is inside a cell)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    full_text = "".join(run.text for run in p.runs)
                    if "Rate of Payment" in full_text and "$" in full_text:
                        new_text = full_text.replace("Rate of Payment: $/hour on Corp to Corp",
                                                 f"Rate of Payment: ${rate}/hour on Corp to Corp")
                        new_text = new_text.replace("Rate of Payment:$/hour on Corp to Corp",
                                                 f"Rate of Payment: ${rate}/hour on Corp to Corp")
                        for run in p.runs:
                            run.text = ""
                        p.add_run(new_text)


    # Replace the updated placeholder for other party
    replace_exact_text_in_runs(doc, "Other party company name", other_party)
    replace_exact_text_in_runs(doc, "Other Party Company name", other_party)

    safe_cand = secure_filename(candidate) or "Candidate"
    out_docx = os.path.join(STATIC_OUT, f"WO_{safe_cand}.docx")
    out_pdf  = os.path.join(STATIC_OUT, f"WO_{safe_cand}.pdf")
    doc.save(out_docx)

    # Try PDF export
    ok, err = save_pdf_if_possible(out_docx, out_pdf)
    if not ok:
        flash("DOCX generated. PDF export unavailable on this system. You can convert to PDF locally.", "warning")

    return redirect(url_for("download_page"))

@app.route("/downloads")
def download_page():
    # List generated files for convenience
    files = sorted(os.listdir(STATIC_OUT))
    return render_template("downloads.html", files=files)

@app.route("/static/output/<path:filename>")
def serve_output(filename):
    return send_from_directory(STATIC_OUT, filename, as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True, host="0.0.0.0", port=5000)
