import os
import threading
from flask import Flask, request, render_template, send_file, jsonify
from builder import generate_student_report
from docx2pdf import convert
import pythoncom

app = Flask(__name__)
BASE_DIR = r"d:\Report creater VIT"
REPORTS_DIR = os.path.join(BASE_DIR, "generated_reports")

os.makedirs(REPORTS_DIR, exist_ok=True)

def generate_pdf_thread(docx_path, pdf_path):
    # Need to initialize COM in new thread
    pythoncom.CoInitialize()
    try:
        convert(docx_path, pdf_path)
    finally:
        pythoncom.CoUninitialize()

@app.route("/")
def index():
    return render_template("index.html")

@app.route("/generate", methods=["POST"])
def generate():
    data = request.json
    name = data.get("name", "Student Name")
    usn = data.get("usn", "1VI22EC000")
    
    # Clean filename
    safe_name = "".join(c for c in name if c.isalnum() or c in " _-").strip().replace(" ", "_")
    docx_filename = f"{usn}_{safe_name}_Report.docx"
    pdf_filename = f"{usn}_{safe_name}_Report.pdf"
    
    docx_path = os.path.join(REPORTS_DIR, docx_filename)
    pdf_path = os.path.join(REPORTS_DIR, pdf_filename)
    
    # Generate DOCX
    try:
        generate_student_report(name, usn, docx_path)
    except Exception as e:
        return jsonify({"error": str(e)}), 500
        
    # Generate PDF in thread (takes a few seconds)
    t = threading.Thread(target=generate_pdf_thread, args=(docx_path, pdf_path))
    t.start()
    t.join() # Wait for PDF generation so we can serve it
    
    return jsonify({
        "success": True,
        "docx_url": f"/download/{docx_filename}",
        "pdf_url": f"/download/{pdf_filename}"
    })

@app.route("/download/<filename>")
def download(filename):
    return send_file(os.path.join(REPORTS_DIR, filename), as_attachment=True)

if __name__ == "__main__":
    app.run(debug=True, port=5000)
