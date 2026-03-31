import os
import io

from flask import Flask, render_template, request, send_file, session, redirect, url_for, jsonify
from xhtml2pdf import pisa
from docx import Document
from docx.shared import Pt

app = Flask(__name__)
app.secret_key = os.environ.get("RESUME_BUILDER_SECRET_KEY", "dev-secret-key-change-me")


def _require_login():
    return 'user' in session


def _get_resume_payload():
    if request.is_json:
        payload = request.get_json(silent=True) or {}
    else:
        payload = request.form.to_dict(flat=True)
        if "resume" in payload:
            # dashboard sends a JSON string in the "resume" field
            import json

            try:
                payload = json.loads(payload.get("resume") or "{}") or {}
            except json.JSONDecodeError:
                payload = {}
    return payload if isinstance(payload, dict) else {}


def _safe_text(v, default=""):
    if v is None:
        return default
    if isinstance(v, (int, float)):
        return str(v)
    if isinstance(v, str):
        return v.strip()
    return default


def _safe_list(v):
    if isinstance(v, list):
        return v
    return []


def _render_resume_html(resume: dict) -> str:
    name = _safe_text(resume.get("name"), "Your Name")
    title = _safe_text(resume.get("title"), "")
    contact = _safe_text(resume.get("contact"), "")
    linkedin = _safe_text(resume.get("linkedin"), "")
    summary = _safe_text(resume.get("summary"), "")
    skills = _safe_text(resume.get("skills"), "")
    extras = _safe_text(resume.get("extras"), "")
    languages = _safe_text(resume.get("languages"), "")

    exp = _safe_list(resume.get("exp"))
    edu = _safe_list(resume.get("edu"))
    projects = _safe_list(resume.get("project"))
    certs = _safe_list(resume.get("cert"))

    def esc(s: str) -> str:
        return (
            s.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
        )

    def section(title_text: str, inner_html: str) -> str:
        if not inner_html.strip():
            return ""
        return f"""
        <div class="section">
          <div class="section-title">{esc(title_text)}</div>
          {inner_html}
        </div>
        """

    exp_html = "".join(
        f"""
        <div class="item">
          <div class="item-title">{esc(_safe_text(i.get("company")))}</div>
          <div class="item-sub">{esc(_safe_text(i.get("role")))}</div>
          <div class="item-body">{esc(_safe_text(i.get("desc")))}</div>
        </div>
        """
        for i in exp
    )
    edu_html = "".join(
        f"""
        <div class="item">
          <div class="item-title">{esc(_safe_text(i.get("institution")) or _safe_text(i.get("school")))}</div>
          <div class="item-sub">{esc(_safe_text(i.get("level")))}{" | " + esc(_safe_text(i.get("year"))) if _safe_text(i.get("year")) else ""}</div>
          <div class="item-body">{esc(_safe_text(i.get("degree")))}</div>
        </div>
        """
        for i in edu
    )
    proj_html = "".join(
        f"""
        <div class="item">
          <div class="item-title">{esc(_safe_text(i.get("title")))}</div>
          <div class="item-sub">{esc(_safe_text(i.get("tech")))}</div>
          <div class="item-body">{esc(_safe_text(i.get("desc")))}</div>
        </div>
        """
        for i in projects
    )
    cert_html = "".join(
        f"""
        <div class="item">
          <div class="item-title">{esc(_safe_text(i.get("name")))}</div>
          <div class="item-sub">{esc(_safe_text(i.get("issuer")))}{" | " + esc(_safe_text(i.get("year"))) if _safe_text(i.get("year")) else ""}</div>
        </div>
        """
        for i in certs
    )

    skills_lines = [ln.strip() for ln in skills.splitlines() if ln.strip()]
    skills_html = "".join(f"<div class='skill'>{esc(ln)}</div>" for ln in skills_lines)

    html = f"""
    <html>
      <head>
        <meta charset="utf-8" />
        <style>
          @page {{ size: A4; margin: 18mm; }}
          body {{ font-family: Arial, sans-serif; font-size: 11pt; color: #0f172a; }}
          .header {{ margin-bottom: 12pt; }}
          .name {{ font-size: 22pt; font-weight: 700; letter-spacing: 0.5px; text-transform: uppercase; }}
          .title {{ font-size: 12pt; color: #4f46e5; font-weight: 700; margin-top: 2pt; }}
          .contact {{ font-size: 10pt; color: #475569; margin-top: 6pt; padding-bottom: 6pt; border-bottom: 1px solid #e2e8f0; }}
          .section {{ margin-top: 12pt; }}
          .section-title {{ font-size: 10pt; font-weight: 800; color: #4f46e5; text-transform: uppercase; margin-bottom: 6pt; border-bottom: 1px solid #e2e8f0; padding-bottom: 4pt; }}
          .item {{ margin-bottom: 8pt; }}
          .item-title {{ font-weight: 800; font-size: 11pt; }}
          .item-sub {{ color: #4f46e5; font-size: 10pt; margin-top: 1pt; }}
          .item-body {{ color: #334155; font-size: 10pt; margin-top: 2pt; line-height: 1.35; white-space: pre-wrap; }}
          .summary {{ color: #334155; font-size: 10pt; line-height: 1.4; white-space: pre-wrap; }}
          .skills {{ margin-top: 4pt; }}
          .skill {{ display: inline-block; padding: 3pt 6pt; margin: 2pt 4pt 0 0; border: 1px solid #e2e8f0; border-radius: 8pt; font-size: 9pt; color: #0f172a; }}
        </style>
      </head>
      <body>
        <div class="header">
          <div class="name">{esc(name)}</div>
          {"<div class='title'>" + esc(title) + "</div>" if title else ""}
          {"<div class='contact'>" + esc(contact) + "</div>" if contact else ""}
          {"<div class='contact'>LinkedIn: " + esc(linkedin) + "</div>" if linkedin else ""}
        </div>
        {section("Professional Summary", f"<div class='summary'>{esc(summary)}</div>" if summary else "")}
        {section("Experience & Internships", exp_html)}
        {section("Education", edu_html)}
        {section("Academic Projects", proj_html)}
        {section("Certificates", cert_html)}
        {section("Technical Skills", f"<div class='skills'>{skills_html}</div>" if skills_html else "")}
        {section("Languages", f"<div class='summary'>{esc(languages)}</div>" if languages else "")}
        {section("Achievements / Activities", f"<div class='summary'>{esc(extras)}</div>" if extras else "")}
      </body>
    </html>
    """
    return html

# --- LOGIN & DASHBOARD ROUTES ---
@app.route('/', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form.get('username', '').strip() or 'guest'
        session['user'] = username
        return redirect(url_for('dashboard'))
    return render_template("login.html")

@app.route('/dashboard')
def dashboard():
    if not _require_login():
        return redirect(url_for('login'))
    return render_template("dashboard.html")


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))

# --- EXPORT TO PDF ---
@app.route('/export/pdf', methods=['POST'])
def export_pdf():
    if not _require_login():
        return jsonify({"error": "not_authenticated"}), 401

    resume = _get_resume_payload()
    html_content = _render_resume_html(resume)
    pdf_out = io.BytesIO()
    pisa_status = pisa.CreatePDF(io.BytesIO(html_content.encode("UTF-8")), dest=pdf_out)
    if getattr(pisa_status, "err", 0):
        return jsonify({"error": "pdf_generation_failed"}), 500
    pdf_out.seek(0)
    return send_file(pdf_out, mimetype='application/pdf', as_attachment=True, download_name="resume.pdf")

# --- EXPORT TO DOCX ---
@app.route('/export/docx', methods=['POST'])
def export_docx():
    if not _require_login():
        return jsonify({"error": "not_authenticated"}), 401

    resume = _get_resume_payload()
    name = _safe_text(resume.get("name"), "Your Name")
    title = _safe_text(resume.get("title"), "")
    contact = _safe_text(resume.get("contact"), "")
    linkedin = _safe_text(resume.get("linkedin"), "")
    summary = _safe_text(resume.get("summary"), "")
    skills = _safe_text(resume.get("skills"), "")
    extras = _safe_text(resume.get("extras"), "")
    languages = _safe_text(resume.get("languages"), "")
    exp = _safe_list(resume.get("exp"))
    edu = _safe_list(resume.get("edu"))
    projects = _safe_list(resume.get("project"))
    certs = _safe_list(resume.get("cert"))

    doc = Document()
    doc.add_heading(name, 0)
    if title:
        p = doc.add_paragraph(title)
        p.runs[0].font.size = Pt(12)
    if contact:
        doc.add_paragraph(contact)
    if linkedin:
        doc.add_paragraph(f"LinkedIn: {linkedin}")

    if summary:
        doc.add_heading("Professional Summary", level=1)
        doc.add_paragraph(summary)

    if exp:
        doc.add_heading("Experience & Internships", level=1)
        for i in exp:
            company = _safe_text(i.get("company"))
            role = _safe_text(i.get("role"))
            desc = _safe_text(i.get("desc"))
            heading = " — ".join([x for x in [company, role] if x])
            if heading:
                doc.add_paragraph(heading, style="List Bullet")
            if desc:
                doc.add_paragraph(desc)

    if edu:
        doc.add_heading("Education", level=1)
        for i in edu:
            school = _safe_text(i.get("institution")) or _safe_text(i.get("school"))
            level = _safe_text(i.get("level"))
            degree = _safe_text(i.get("degree"))
            year = _safe_text(i.get("year"))
            line = " — ".join([x for x in [school, level, degree] if x]) + (f" ({year})" if year else "")
            if line:
                doc.add_paragraph(line, style="List Bullet")

    if projects:
        doc.add_heading("Academic Projects", level=1)
        for i in projects:
            ptitle = _safe_text(i.get("title"))
            tech = _safe_text(i.get("tech"))
            desc = _safe_text(i.get("desc"))
            heading = ptitle + (f" ({tech})" if tech else "")
            if heading.strip():
                doc.add_paragraph(heading, style="List Bullet")
            if desc:
                doc.add_paragraph(desc)

    if certs:
        doc.add_heading("Certificates", level=1)
        for i in certs:
            name_cert = _safe_text(i.get("name"))
            issuer = _safe_text(i.get("issuer"))
            year = _safe_text(i.get("year"))
            line = " — ".join([x for x in [name_cert, issuer] if x]) + (f" ({year})" if year else "")
            if line.strip():
                doc.add_paragraph(line, style="List Bullet")

    if skills.strip():
        doc.add_heading("Technical Skills", level=1)
        for ln in [x.strip() for x in skills.splitlines() if x.strip()]:
            doc.add_paragraph(ln, style="List Bullet")

    if languages.strip():
        doc.add_heading("Languages", level=1)
        for ln in [x.strip() for x in languages.splitlines() if x.strip()]:
            doc.add_paragraph(ln, style="List Bullet")

    if extras.strip():
        doc.add_heading("Achievements / Activities", level=1)
        for ln in [x.strip() for x in extras.splitlines() if x.strip()]:
            doc.add_paragraph(ln, style="List Bullet")

    doc_io = io.BytesIO()
    doc.save(doc_io)
    doc_io.seek(0)
    return send_file(doc_io, mimetype='application/vnd.openxmlformats-officedocument.wordprocessingml.document', as_attachment=True, download_name="resume.docx")

if __name__ == '__main__':
    # Using port 8080 as it's less likely to be blocked
    app.run(debug=True, port=8080, host='0.0.0.0')