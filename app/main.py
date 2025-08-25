import os
import json
import uuid
from datetime import datetime
from flask import Flask, jsonify, request, send_file, render_template_string
from flask_cors import CORS
from werkzeug.utils import secure_filename
from pptx import Presentation
from pptx.oxml.ns import qn
import tempfile
import shutil

app = Flask(__name__)
CORS(app, resources={r"/*": {"origins": "*"}})

UPLOAD_FOLDER = '/data/uploads'
RESULTS_FOLDER = '/data/results'
TEMPLATES_FOLDER = '/data/templates'
ALLOWED_EXTENSIONS = {'pptx'}
PORT = int(os.environ.get('PORT', 5000))

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(RESULTS_FOLDER, exist_ok=True)
os.makedirs(TEMPLATES_FOLDER, exist_ok=True)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def jobs_path():
    return "/data/jobs.json"

def load_jobs():
    try:
        if os.path.exists(jobs_path()):
            with open(jobs_path(), 'r', encoding='utf-8') as f:
                return json.load(f)
    except Exception:
        pass
    return []

def save_jobs(jobs):
    try:
        with open(jobs_path(), 'w', encoding='utf-8') as f:
            json.dump(jobs, f, indent=2, ensure_ascii=False)
        return True
    except Exception:
        return False

def add_job(template_name, replacements, status="completed", result_file=None, error=None):
    jobs = load_jobs()
    job = {
        "id": str(uuid.uuid4()),
        "timestamp": datetime.now().isoformat(),
        "template_name": template_name,
        "replacements": replacements,
        "status": status,
        "result_file": result_file,
        "error": error,
    }
    jobs.append(job)
    jobs[:] = jobs[-50:]
    save_jobs(jobs)
    return job

def process_pptx(template_path, replacements):
    prs = Presentation(template_path)
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                text = shape.text
                for placeholder, value in replacements.items():
                    if placeholder in text:
                        text = text.replace(placeholder, str(value))
                if text != shape.text:
                    shape.text = text
            if hasattr(shape, "text_frame") and shape.text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text:
                            text = run.text
                            for placeholder, value in replacements.items():
                                if placeholder in text:
                                    text = text.replace(placeholder, str(value))
                            if text != run.text:
                                run.text = text
            if hasattr(shape, "table") and shape.table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text:
                            text = cell.text
                            for placeholder, value in replacements.items():
                                if placeholder in text:
                                    text = text.replace(placeholder, str(value))
                            if text != cell.text:
                                cell.text = text

    tmp_dir = tempfile.mkdtemp()
    out_path = os.path.join(tmp_dir, f"processed_{os.path.basename(template_path)}")
    prs.save(out_path)
    return out_path, tmp_dir

@app.route('/health', methods=['GET'])
def health():
    return jsonify({
        "status": "healthy",
        "service": "Power-Point-Basics",
        "total_jobs": len(load_jobs()),
    })

@app.route('/upload', methods=['POST'])
def upload_template():
    if 'file' not in request.files:
        return jsonify({"status": "error", "message": "No file provided"}), 400
    file = request.files['file']
    if file.filename == '':
        return jsonify({"status": "error", "message": "No file selected"}), 400
    if not allowed_file(file.filename):
        return jsonify({"status": "error", "message": "Only PPTX files are allowed"}), 400
    filename = secure_filename(file.filename)
    path = os.path.join(TEMPLATES_FOLDER, filename)
    file.save(path)
    return jsonify({"status": "success", "template_name": filename})

@app.route('/process', methods=['POST'])
def process_template():
    data = request.get_json() or {}
    template_name = data.get('template_name')
    replacements = data.get('replacements', {})
    if not template_name:
        return jsonify({"status": "error", "message": "Template name is required"}), 400
    template_path = os.path.join(TEMPLATES_FOLDER, template_name)
    if not os.path.exists(template_path):
        return jsonify({"status": "error", "message": "Template not found"}), 404
    out_path, tmp_dir = process_pptx(template_path, replacements)
    final_path = os.path.join(RESULTS_FOLDER, f"result_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{template_name}")
    shutil.copy2(out_path, final_path)
    shutil.rmtree(tmp_dir)
    job = add_job(template_name, {"replacements": replacements}, "completed", final_path)
    return jsonify({"status": "success", "job_id": job["id"], "result_file": final_path})

@app.route('/templates', methods=['GET'])
def list_templates():
    files = [f for f in os.listdir(TEMPLATES_FOLDER) if f.endswith('.pptx')]
    return jsonify({"status": "success", "templates": files})

@app.route('/results', methods=['GET'])
def list_results():
    files = [f for f in os.listdir(RESULTS_FOLDER) if f.endswith('.pptx')]
    return jsonify({"status": "success", "results": files})

@app.route('/download/<filename>', methods=['GET'])
def download_result(filename):
    path = os.path.join(RESULTS_FOLDER, filename)
    if not os.path.exists(path):
        return jsonify({"status": "error", "message": "File not found"}), 404
    return send_file(path, as_attachment=True)

def find_text_in_slides(template_path, search_text):
    prs = Presentation(template_path)
    matches = []
    for idx, slide in enumerate(prs.slides):
        found = False
        for shape in slide.shapes:
            if hasattr(shape, "text") and shape.text:
                if search_text.lower() in shape.text.lower():
                    found = True
                    break
            if hasattr(shape, "text_frame") and shape.text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text and search_text.lower() in run.text.lower():
                            found = True
                            break
                    if found:
                        break
                if found:
                    break
            if hasattr(shape, "table") and shape.table:
                for row in shape.table.rows:
                    for cell in row.cells:
                        if cell.text and search_text.lower() in cell.text.lower():
                            found = True
                            break
                    if found:
                        break
                if found:
                    break
            if hasattr(shape, "shapes") and shape.shapes:
                for sub in shape.shapes:
                    if hasattr(sub, "text") and sub.text and search_text.lower() in sub.text.lower():
                        found = True
                        break
                if found:
                    break
            if hasattr(shape, "placeholder_format") and shape.placeholder_format:
                if hasattr(shape, "text") and shape.text and search_text.lower() in shape.text.lower():
                    found = True
                    break
        if found:
            matches.append(idx + 1)
    return matches

def delete_slide(prs: Presentation, index: int) -> None:
    sldIdLst = prs.slides._sldIdLst
    sldIds = list(sldIdLst.findall(qn('p:sldId')))
    rId = sldIds[index].get(qn('r:id'))
    prs.part.drop_rel(rId)
    sldIdLst.remove(sldIds[index])

def delete_slides_from_presentation(template_path, slide_indices):
    prs = Presentation(template_path)
    zero_based = [i - 1 for i in slide_indices]
    max_idx = len(prs.slides) - 1
    invalid = [i for i in zero_based if i < 0 or i > max_idx]
    if invalid:
        raise Exception(f"Invalid slide numbers: {[i+1 for i in invalid]}. Valid range is 1-{len(prs.slides)}")
    zero_based.sort(reverse=True)
    deleted = 0
    for idx in zero_based:
        try:
            delete_slide(prs, idx)
            deleted += 1
        except Exception:
            continue
    tmp_dir = tempfile.mkdtemp()
    out_path = os.path.join(tmp_dir, f"deleted_slides_{os.path.basename(template_path)}")
    prs.save(out_path)
    return out_path, tmp_dir, deleted

@app.route('/jobs', methods=['GET'])
def get_jobs():
    jobs = load_jobs()
    limit = request.args.get('limit', type=int, default=20)
    offset = request.args.get('offset', type=int, default=0)
    return jsonify({
        "status": "success",
        "total": len(jobs),
        "limit": limit,
        "offset": offset,
        "jobs": jobs[offset: offset + limit]
    })

@app.route('/jobs/<job_id>', methods=['GET'])
def get_job(job_id):
    jobs = load_jobs()
    for job in jobs:
        if job.get("id") == job_id:
            return jsonify({"status": "success", "job": job})
    return jsonify({"status": "error", "message": "Job not found"}), 404

@app.route('/test', methods=['GET'])
def test_powerpoint():
    try:
        templates = []
        for name in os.listdir(TEMPLATES_FOLDER):
            if name.endswith('.pptx'):
                path = os.path.join(TEMPLATES_FOLDER, name)
                templates.append({
                    "name": name,
                    "size": os.path.getsize(path)
                })
        results = []
        for name in os.listdir(RESULTS_FOLDER):
            if name.endswith('.pptx'):
                path = os.path.join(RESULTS_FOLDER, name)
                results.append({
                    "name": name,
                    "size": os.path.getsize(path)
                })
        return jsonify({"status": "success", "templates": templates, "results": results})
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/debug-template/<filename>', methods=['GET'])
def debug_template(filename):
    path = os.path.join(TEMPLATES_FOLDER, filename)
    if not os.path.exists(path):
        return jsonify({"status": "error", "message": "Template not found"}), 404
    prs = Presentation(path)
    info = {"filename": filename, "slides": [], "total_shapes": 0, "text_elements": 0, "placeholders_found": []}
    for s_idx, slide in enumerate(prs.slides):
        slide_info = {"slide_number": s_idx + 1, "shapes": [], "shape_count": len(slide.shapes)}
        info["total_shapes"] += len(slide.shapes)
        for shape in slide.shapes:
            has_text = hasattr(shape, 'text') and bool(shape.text)
            has_tf = hasattr(shape, 'text_frame') and shape.text_frame is not None
            shape_info = {
                "type": str(getattr(shape, 'shape_type', 'Unknown')),
                "name": getattr(shape, 'name', 'Unknown'),
                "has_text": has_text,
                "has_text_frame": has_tf,
                "text_content": "",
                "text_length": 0,
            }
            if has_text:
                shape_info["text_content"] = shape.text
                shape_info["text_length"] = len(shape.text)
                info["text_elements"] += 1
                if shape.text.strip():
                    info["placeholders_found"].append({"slide": s_idx + 1, "shape_type": shape_info["type"], "text": shape.text, "type": "direct_text"})
            elif has_tf:
                texts = []
                for paragraph in shape.text_frame.paragraphs:
                    for run in paragraph.runs:
                        if run.text:
                            texts.append(run.text)
                            info["text_elements"] += 1
                            if run.text.strip():
                                info["placeholders_found"].append({"slide": s_idx + 1, "shape_type": shape_info["type"], "text": run.text, "type": "text_frame"})
                shape_info["text_content"] = " ".join(texts)
                shape_info["text_length"] = len(shape_info["text_content"])
            slide_info["shapes"].append(shape_info)
        info["slides"].append(slide_info)
    return jsonify({"status": "success", "template_info": info})

@app.route('/search-text', methods=['POST'])
def search_text_in_template():
    data = request.get_json() or {}
    template_name = data.get('template_name')
    search_text = data.get('search_text')
    if not template_name:
        return jsonify({"status": "error", "message": "Template name is required"}), 400
    if not search_text:
        return jsonify({"status": "error", "message": "Search text is required"}), 400
    path = os.path.join(TEMPLATES_FOLDER, template_name)
    if not os.path.exists(path):
        return jsonify({"status": "error", "message": "Template not found"}), 404
    matches = find_text_in_slides(path, search_text)
    return jsonify({"status": "success", "template_name": template_name, "search_text": search_text, "matching_slides": matches, "total_matches": len(matches)})

@app.route('/delete-slides', methods=['POST'])
def delete_slides():
    data = request.get_json() or {}
    template_name = data.get('template_name')
    slide_indices = data.get('slide_indices', [])
    if not template_name:
        return jsonify({"status": "error", "message": "Template name is required"}), 400
    if not slide_indices:
        return jsonify({"status": "error", "message": "Slide indices are required"}), 400
    if not isinstance(slide_indices, list):
        return jsonify({"status": "error", "message": "Slide indices must be a list"}), 400
    try:
        slide_indices = [int(i) for i in slide_indices]
        if any(i <= 0 for i in slide_indices):
            return jsonify({"status": "error", "message": "Slide indices must be positive numbers"}), 400
    except ValueError:
        return jsonify({"status": "error", "message": "Slide indices must be valid numbers"}), 400
    path = os.path.join(TEMPLATES_FOLDER, template_name)
    if not os.path.exists(path):
        return jsonify({"status": "error", "message": "Template not found"}), 404
    try:
        out_path, tmp_dir, deleted_count = delete_slides_from_presentation(path, slide_indices)
        final_path = os.path.join(RESULTS_FOLDER, f"deleted_slides_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{template_name}")
        shutil.copy2(out_path, final_path)
        shutil.rmtree(tmp_dir)
        job = add_job(template_name, {"deleted_slides": slide_indices, "deleted_count": deleted_count}, "completed", final_path)
        return jsonify({
            "status": "success",
            "message": f"Successfully deleted {deleted_count} slides",
            "job_id": job["id"],
            "result_file": final_path,
            "template_name": template_name,
            "requested_deletions": slide_indices,
            "slides_deleted": deleted_count
        })
    except Exception as e:
        return jsonify({"status": "error", "message": str(e)}), 500

@app.route('/', methods=['GET'])
def index():
    templates = []
    results = []
    jobs = load_jobs()
    try:
        for filename in os.listdir(TEMPLATES_FOLDER):
            if filename.endswith('.pptx'):
                templates.append(filename)
    except Exception:
        pass
    try:
        for filename in os.listdir(RESULTS_FOLDER):
            if filename.endswith('.pptx'):
                results.append(filename)
    except Exception:
        pass

    html_template = """
    <!DOCTYPE html>
    <html>
    <head>
        <title>PowerPoint Manipulator</title>
        <meta charset="utf-8">
        <style>
            body { font-family: Arial, sans-serif; margin: 20px; background: #f5f5f5; }
            .container { max-width: 1200px; margin: 0 auto; }
            .header { background: white; padding: 20px; border-radius: 8px; margin-bottom: 20px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
            .section { background: white; padding: 20px; border-radius: 8px; margin-bottom: 20px; box-shadow: 0 2px 4px rgba(0,0,0,0.1); }
            input[type="text"], input[type="file"] { width: 70%; padding: 10px; border: 1px solid #ddd; border-radius: 4px; margin-right: 10px; margin-bottom: 10px; }
            button { padding: 10px 20px; background: #007bff; color: white; border: none; border-radius: 4px; cursor: pointer; margin-right: 10px; }
            button:hover { background: #0056b3; }
            .success { color: #388e3c; background: #e8f5e8; padding: 10px; border-radius: 4px; margin: 10px 0; }
            .error { color: #d32f2f; background: #ffebee; padding: 10px; border-radius: 4px; margin: 10px 0; }
            .info { color: #1976d2; background: #e3f2fd; padding: 10px; border-radius: 4px; margin: 10px 0; }
            .file-list { max-height: 200px; overflow-y: auto; border: 1px solid #ddd; padding: 10px; border-radius: 4px; background: #f9f9f9; }
            .file-item { padding: 5px; border-bottom: 1px solid #eee; }
            .file-item:last-child { border-bottom: none; }
            .placeholder-input { display: flex; align-items: center; margin-bottom: 10px; }
            .placeholder-input input { flex: 1; margin-right: 10px; }
            .placeholder-input button { margin: 0; }
            .replacements-container { border: 1px solid #ddd; padding: 15px; border-radius: 4px; background: #f9f9f9; }
        </style>
    </head>
    <body>
        <div class="container">
            <div class="header">
                <h1>📊 PowerPoint Manipulator</h1>
                <p>Upload PowerPoint templates and replace text placeholders with custom content</p>
                <p><strong>Total Jobs:</strong> {{ total_jobs }} | <strong>Templates:</strong> {{ templates|length }} | <strong>Results:</strong> {{ results|length }}</p>
            </div>
            <div class="section">
                <h3>📤 Upload Template</h3>
                <input type="file" id="templateFile" accept=".pptx">
                <button onclick="uploadTemplate()">Upload Template</button>
                <div id="uploadResult"></div>
            </div>
            <div class="section">
                <h3>🔄 Process Template</h3>
                <select id="templateSelect">
                    <option value="">Select a template...</option>
                    {% for template in templates %}
                    <option value="{{ template }}">{{ template }}</option>
                    {% endfor %}
                </select>
                <br><br>
                <div class="replacements-container">
                    <h4>Text Replacements</h4>
                    <p><strong>No braces needed!</strong> Just type the exact text you want to replace (e.g., "Company Name")</p>
                    <div id="replacementsList">
                        <div class="placeholder-input">
                            <input type="text" placeholder="Text to replace (e.g., Company Name)" class="placeholder-name">
                            <input type="text" placeholder="Replacement text" class="replacement-text">
                            <button onclick="removePlaceholder(this)" style="background: #dc3545;">Remove</button>
                        </div>
                    </div>
                    <button onclick="addPlaceholder()" style="background: #28a745;">Add Placeholder</button>
                    <br><br>
                    <button onclick="processTemplate()">Process Template</button>
                </div>
                <div id="processResult"></div>
            </div>
            <div class="section">
                <h3>📁 Templates</h3>
                <div class="file-list">
                    {% if templates %}
                        {% for template in templates %}
                        <div class="file-item">{{ template }}</div>
                        {% endfor %}
                    {% else %}
                        <p>No templates uploaded yet.</p>
                    {% endif %}
                </div>
            </div>
            <div class="section">
                <h3>📊 Results</h3>
                <div class="file-list">
                    {% if results %}
                        {% for result in results %}
                        <div class="file-item">
                            {{ result }}
                            <button onclick="downloadFile('{{ result }}')" style="padding: 5px 10px; font-size: 12px;">Download</button>
                        </div>
                        {% endfor %}
                    {% else %}
                        <p>No results generated yet.</p>
                    {% endif %}
                </div>
            </div>
            <div class="section">
                <h3>📋 Recent Jobs</h3>
                <div class="file-list">
                    {% if jobs %}
                        {% for job in jobs[-10:]|reverse %}
                        <div class="file-item">
                            <strong>{{ job.template_name }}</strong> - {{ job.status }} - {{ job.timestamp[:19].replace('T', ' ') }}
                            {% if job.status == 'completed' %}
                                <button onclick="downloadFile('{{ job.result_file.split('/')[-1] }}')" style="padding: 5px 10px; font-size: 12px;">Download</button>
                            {% endif %}
                        </div>
                        {% endfor %}
                    {% else %}
                        <p>No jobs processed yet.</p>
                    {% endif %}
                </div>
            </div>
            <div class="section">
                <h3>🔍 Search Text in Template</h3>
                <select id="searchTemplateSelect">
                    <option value="">Select a template...</option>
                    {% for template in templates %}
                    <option value="{{ template }}">{{ template }}</option>
                    {% endfor %}
                </select>
                <br><br>
                <input type="text" id="searchTextInput" placeholder="Enter text to search for..." style="width: 50%;">
                <button onclick="searchTextInTemplate()" style="background: #17a2b8;">Search Text</button>
                <div id="searchResult"></div>
            </div>
            <div class="section">
                <h3>🗑️ Delete Slides from Template</h3>
                <select id="deleteTemplateSelect">
                    <option value="">Select a template...</option>
                    {% for template in templates %}
                    <option value="{{ template }}">{{ template }}</option>
                    {% endfor %}
                </select>
                <br><br>
                <input type="text" id="deleteSlidesInput" placeholder="Enter slide numbers to delete (e.g., 1,3,5)" style="width: 50%;">
                <p style="font-size: 12px; color: #666; margin: 5px 0;">💡 Enter slide numbers separated by commas (e.g., 1,3,5)</p>
                <button onclick="deleteSlidesFromTemplate()" style="background: #dc3545;">Delete Slides</button>
                <div id="deleteResult"></div>
            </div>
            <div class="section">
                <h3>🔧 Debug & Testing</h3>
                <button onclick="testService()" style="background: #6f42c1;">Test Service</button>
                <button onclick="checkLogs()" style="background: #fd7e14;">Check Logs</button>
                <button onclick="debugTemplate()" style="background: #e83e8c;">Debug Template</button>
                <div id="debugResult"></div>
            </div>
        </div>
        <script>
            function uploadTemplate() {
                const fileInput = document.getElementById('templateFile');
                const resultDiv = document.getElementById('uploadResult');
                if (!fileInput.files[0]) { resultDiv.innerHTML = '<div class="error">Please select a file</div>'; return; }
                const formData = new FormData();
                formData.append('file', fileInput.files[0]);
                fetch('/upload', { method: 'POST', body: formData })
                .then(r => r.json()).then(data => {
                    resultDiv.innerHTML = data.status === 'success' ? '<div class="success">Template uploaded successfully!</div>' : '<div class="error">Error: ' + data.message + '</div>';
                    if (data.status === 'success') setTimeout(() => location.reload(), 1000);
                }).catch(err => { resultDiv.innerHTML = '<div class="error">Error: ' + err.message + '</div>'; });
            }
            function addPlaceholder() {
                const c = document.getElementById('replacementsList');
                const d = document.createElement('div');
                d.className = 'placeholder-input';
                d.innerHTML = `
                    <input type="text" placeholder="Placeholder name (e.g., company_name)" class="placeholder-name">
                    <input type="text" placeholder="Replacement text" class="replacement-text">
                    <button onclick="removePlaceholder(this)" style="background: #dc3545;">Remove</button>`;
                c.appendChild(d);
            }
            function removePlaceholder(btn) { btn.parentElement.remove(); }
            function processTemplate() {
                const templateName = document.getElementById('templateSelect').value;
                const resultDiv = document.getElementById('processResult');
                if (!templateName) { resultDiv.innerHTML = '<div class="error">Please select a template</div>'; return; }
                const replacements = {}; document.querySelectorAll('.placeholder-input').forEach(n => { const a=n.querySelector('.placeholder-name').value; const b=n.querySelector('.replacement-text').value; if (a&&b) replacements[a]=b; });
                if (Object.keys(replacements).length === 0) { resultDiv.innerHTML = '<div class="error">Please add at least one placeholder replacement</div>'; return; }
                resultDiv.innerHTML = '<div class="info">Processing template...</div>';
                fetch('/process', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ template_name: templateName, replacements }) })
                .then(r => r.json()).then(data => {
                    resultDiv.innerHTML = data.status === 'success' ? '<div class="success">Template processed successfully! Job ID: ' + data.job_id + '</div>' : '<div class="error">Error: ' + data.message + '</div>';
                    if (data.status === 'success') setTimeout(() => location.reload(), 1500);
                }).catch(err => { resultDiv.innerHTML = '<div class="error">Error: ' + err.message + '</div>'; });
            }
            function downloadFile(filename) { window.open('/download/' + filename, '_blank'); }
            function testService() {
                const resultDiv = document.getElementById('debugResult');
                resultDiv.innerHTML = '<div class="info">Testing service...</div>';
                fetch('/test').then(r=>r.json()).then(data=>{
                    if (data.status==='success') {
                        let html = '<div class="success"><h4>Service Test Results:</h4>';
                        html += '<p><strong>Templates:</strong> ' + data.templates.length + '</p>';
                        html += '<p><strong>Results:</strong> ' + data.results.length + '</p>';
                        html += '</div>';
                        resultDiv.innerHTML = html;
                    } else { resultDiv.innerHTML = '<div class="error">Test failed: ' + data.message + '</div>'; }
                }).catch(err=>{ resultDiv.innerHTML = '<div class="error">Test error: ' + err.message + '</div>'; });
            }
            function checkLogs() {
                const resultDiv = document.getElementById('debugResult');
                resultDiv.innerHTML = '<div class="info"><h4>Logs Info:</h4><p>To check logs, run: <code>docker logs power-point-basics-app</code></p></div>';
            }
            function searchTextInTemplate() {
                const template = document.getElementById('searchTemplateSelect').value;
                const searchText = document.getElementById('searchTextInput').value;
                const resultDiv = document.getElementById('searchResult');
                if (!template) { resultDiv.innerHTML = '<div class="error">Please select a template first</div>'; return; }
                if (!searchText.trim()) { resultDiv.innerHTML = '<div class="error">Please enter text to search for</div>'; return; }
                resultDiv.innerHTML = '<div class="info">Searching for text...</div>';
                fetch('/search-text', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ template_name: template, search_text: searchText }) })
                .then(r=>r.json()).then(data=>{
                    if (data.status==='success') {
                        let html = '<div class="success"><h4>🔍 Text Search Results</h4>';
                        html += `<p><strong>Template:</strong> ${data.template_name}</p>`;
                        html += `<p><strong>Search Text:</strong> "${data.search_text}"</p>`;
                        html += `<p><strong>Total Matches:</strong> ${data.total_matches}</p>`;
                        if (data.matching_slides.length>0) { html += `<p><strong>🎯 Slides:</strong> ${data.matching_slides.join(', ')}</p>`; }
                        html += '</div>';
                        resultDiv.innerHTML = html;
                    } else { resultDiv.innerHTML = '<div class="error">Search failed: ' + data.message + '</div>'; }
                }).catch(err=>{ resultDiv.innerHTML = '<div class="error">Search error: ' + err.message + '</div>'; });
            }
            function deleteSlidesFromTemplate() {
                const template = document.getElementById('deleteTemplateSelect').value;
                const slidesRaw = document.getElementById('deleteSlidesInput').value;
                const resultDiv = document.getElementById('deleteResult');
                if (!template) { resultDiv.innerHTML = '<div class="error">Please select a template first</div>'; return; }
                if (!slidesRaw.trim()) { resultDiv.innerHTML = '<div class="error">Please enter slide numbers to delete</div>'; return; }
                const slideNumbers = slidesRaw.split(',').map(s=>s.trim()).filter(Boolean);
                for (let s of slideNumbers) { if (isNaN(s) || parseInt(s)<=0) { resultDiv.innerHTML = '<div class="error">All slide numbers must be positive numbers</div>'; return; } }
                resultDiv.innerHTML = '<div class="info">Deleting slides...</div>';
                fetch('/delete-slides', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ template_name: template, slide_indices: slideNumbers.map(s=>parseInt(s)) }) })
                .then(r=>r.json()).then(data=>{
                    if (data.status==='success') {
                        let html = '<div class="success"><h4>🗑️ Slides Deleted Successfully:</h4>';
                        html += `<p><strong>Template:</strong> ${data.template_name}</p>`;
                        html += `<p><strong>Slides Deleted:</strong> ${data.slides_deleted}</p>`;
                        html += `<p><strong>Requested Deletions:</strong> ${data.requested_deletions.join(', ')}</p>`;
                        html += `<p><strong>Job ID:</strong> ${data.job_id}</p>`;
                        html += '</div>';
                        resultDiv.innerHTML = html;
                        setTimeout(()=>location.reload(),1500);
                    } else { resultDiv.innerHTML = '<div class="error">Delete failed: ' + data.message + '</div>'; }
                }).catch(err=>{ resultDiv.innerHTML = '<div class="error">Delete error: ' + err.message + '</div>'; });
            }
            function debugTemplate() {
                const template = document.getElementById('templateSelect').value;
                const resultDiv = document.getElementById('debugResult');
                if (!template) { resultDiv.innerHTML = '<div class="error">Please select a template first</div>'; return; }
                resultDiv.innerHTML = '<div class="info">Analyzing template structure...</div>';
                fetch('/debug-template/' + template).then(r=>r.json()).then(data=>{
                    if (data.status==='success') {
                        const info = data.template_info;
                        let html = '<div class="success"><h4>Template Analysis Results:</h4>';
                        html += `<p><strong>File:</strong> ${info.filename}</p>`;
                        html += `<p><strong>Total Slides:</strong> ${info.slides.length}</p>`;
                        html += `<p><strong>Total Shapes:</strong> ${info.total_shapes}</p>`;
                        html += `<p><strong>Text Elements:</strong> ${info.text_elements}</p>`;
                        if (info.placeholders_found.length>0) {
                            html += `<h5>🎯 Text Elements Found (${info.placeholders_found.length}):</h5>`;
                            html += '<ul>';
                            info.placeholders_found.forEach(ph=>{ html += `<li><strong>Slide ${ph.slide}</strong>: "${ph.text}"</li>`; });
                            html += '</ul>';
                        } else { html += '<h5>⚠️ No text elements found!</h5>'; }
                        html += '</div>';
                        resultDiv.innerHTML = html;
                    } else { resultDiv.innerHTML = '<div class="error">Debug failed: ' + data.message + '</div>'; }
                }).catch(err=>{ resultDiv.innerHTML = '<div class="error">Debug error: ' + err.message + '</div>'; });
            }
        </script>
    </body>
    </html>
    """
    return render_template_string(html_template, templates=templates, results=results, jobs=jobs, total_jobs=len(jobs))

if __name__ == "__main__":
    app.run(host='0.0.0.0', port=PORT)

@app.route('/openapi.json', methods=['GET'])
def openapi_spec():
    spec = {
        "openapi": "3.0.0",
        "info": {
            "title": "Power-Point-Basics API",
            "version": "1.0.0",
            "description": "API for processing PowerPoint files: upload, process text replacements, search text, delete slides, list/download results, jobs, and debug endpoints."
        },
        "servers": [{"url": f"http://localhost:{PORT}"}],
        "paths": {
            "/health": {"get": {"summary": "Health check", "responses": {"200": {"description": "OK"}}}},
            "/upload": {"post": {"summary": "Upload template (.pptx)", "requestBody": {"required": True, "content": {"multipart/form-data": {"schema": {"type": "object", "properties": {"file": {"type": "string", "format": "binary"}}, "required": ["file"]}}}}, "responses": {"200": {"description": "Uploaded"}}}},
            "/process": {"post": {"summary": "Process template with text replacements", "requestBody": {"required": True, "content": {"application/json": {"schema": {"type": "object", "properties": {"template_name": {"type": "string"}, "replacements": {"type": "object", "additionalProperties": {"type": "string"}}}, "required": ["template_name", "replacements"]}}}}, "responses": {"200": {"description": "Processed"}}}},
            "/templates": {"get": {"summary": "List templates", "responses": {"200": {"description": "OK"}}}},
            "/results": {"get": {"summary": "List results", "responses": {"200": {"description": "OK"}}}},
            "/download/{filename}": {"get": {"summary": "Download result file", "parameters": [{"name": "filename", "in": "path", "required": True, "schema": {"type": "string"}}], "responses": {"200": {"description": "File"}}}},
            "/jobs": {"get": {"summary": "List jobs", "parameters": [{"name": "limit", "in": "query", "required": False, "schema": {"type": "integer"}}, {"name": "offset", "in": "query", "required": False, "schema": {"type": "integer"}}], "responses": {"200": {"description": "OK"}}}},
            "/jobs/{job_id}": {"get": {"summary": "Get job by ID", "parameters": [{"name": "job_id", "in": "path", "required": True, "schema": {"type": "string"}}], "responses": {"200": {"description": "OK"}, "404": {"description": "Not Found"}}}},
            "/test": {"get": {"summary": "Test service", "responses": {"200": {"description": "OK"}}}},
            "/debug-template/{filename}": {"get": {"summary": "Debug template structure", "parameters": [{"name": "filename", "in": "path", "required": True, "schema": {"type": "string"}}], "responses": {"200": {"description": "OK"}, "404": {"description": "Not Found"}}}},
            "/search-text": {"post": {"summary": "Search for text in a template", "requestBody": {"required": True, "content": {"application/json": {"schema": {"type": "object", "properties": {"template_name": {"type": "string"}, "search_text": {"type": "string"}}, "required": ["template_name", "search_text"]}}}}, "responses": {"200": {"description": "OK"}}}},
            "/delete-slides": {"post": {"summary": "Delete slides by numbers", "requestBody": {"required": True, "content": {"application/json": {"schema": {"type": "object", "properties": {"template_name": {"type": "string"}, "slide_indices": {"type": "array", "items": {"type": "integer", "minimum": 1}}}, "required": ["template_name", "slide_indices"]}}}}, "responses": {"200": {"description": "OK"}}}}
        }
    }
    return jsonify(spec)

@app.route('/docs', methods=['GET'])
def docs():
    html = """
    <!doctype html>
    <html>
      <head>
        <meta charset="utf-8" />
        <title>Power-Point-Basics API Docs</title>
        <link rel="stylesheet" href="https://unpkg.com/swagger-ui-dist@5/swagger-ui.css" />
      </head>
      <body>
        <div id="swagger"></div>
        <script src="https://unpkg.com/swagger-ui-dist@5/swagger-ui-bundle.js"></script>
        <script>
          window.ui = SwaggerUIBundle({
            url: '/openapi.json',
            dom_id: '#swagger',
          });
        </script>
      </body>
    </html>
    """
    return html
