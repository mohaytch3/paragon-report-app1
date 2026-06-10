from flask import Flask, render_template, request, send_file, jsonify
import os, uuid, threading, traceback
from report_generator import generate_report

app = Flask(__name__)
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB max upload

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')
OUTPUT_FOLDER = os.path.join(os.path.dirname(__file__), 'outputs')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

# Track job status
jobs = {}

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/generate', methods=['POST'])
def generate():
    job_id = str(uuid.uuid4())[:8]
    jobs[job_id] = {'status': 'running', 'message': 'Starting...'}

    # Save uploaded CSV
    csv_file = request.files.get('noise_csv')
    if not csv_file or csv_file.filename == '':
        return jsonify({'error': 'No noise CSV uploaded'}), 400

    csv_path = os.path.join(UPLOAD_FOLDER, f'{job_id}_noise.csv')
    csv_file.save(csv_path)

    # Get form data
    week_num   = request.form.get('week_num', '').strip()       # e.g. W17
    start_date = request.form.get('start_date', '').strip()     # e.g. 26/05/2026
    end_date   = request.form.get('end_date', '').strip()       # e.g. 01/06/2026
    report_date = request.form.get('report_date', '').strip()   # e.g. 2 June 2026

    if not all([week_num, start_date, end_date, report_date]):
        return jsonify({'error': 'Missing required fields'}), 400

    # Run generation in background thread
    def run():
        try:
            jobs[job_id]['message'] = 'Processing noise data...'
            output_zip = generate_report(
                job_id=job_id,
                csv_path=csv_path,
                week_num=week_num,
                start_date=start_date,
                end_date=end_date,
                report_date=report_date,
                output_dir=OUTPUT_FOLDER,
                jobs=jobs
            )
            jobs[job_id] = {'status': 'done', 'file': output_zip, 'message': 'Complete!'}
        except Exception as e:
            jobs[job_id] = {'status': 'error', 'message': str(e), 'trace': traceback.format_exc()}

    t = threading.Thread(target=run)
    t.daemon = True
    t.start()

    return jsonify({'job_id': job_id})

@app.route('/status/<job_id>')
def status(job_id):
    return jsonify(jobs.get(job_id, {'status': 'unknown'}))

@app.route('/download/<job_id>')
def download(job_id):
    job = jobs.get(job_id)
    if not job or job.get('status') != 'done':
        return 'Not ready', 404
    zip_path = job['file']
    week_num = os.path.basename(zip_path).replace('_report.zip', '')
    return send_file(zip_path, as_attachment=True,
                     download_name=f'PAR-261253-{week_num}-Report.zip')

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=5000)
