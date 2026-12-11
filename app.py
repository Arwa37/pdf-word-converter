import os
import tempfile
import subprocess
import uuid
from pathlib import Path
from flask import Flask, render_template, request, send_file, flash, redirect, url_for
from werkzeug.utils import secure_filename
from pdf2docx import Converter

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'change-this-secret-key')
app.config['MAX_CONTENT_LENGTH'] = 20 * 1024 * 1024  # 20 MB
BASE = Path(tempfile.gettempdir()) / 'file_converter_jobs'
BASE.mkdir(exist_ok=True)

@app.get('/')
def home():
    return render_template('index.html')

@app.get('/health')
def health():
    return {'status': 'ok'}

@app.post('/convert')
def convert():
    direction = request.form.get('direction')
    uploaded = request.files.get('file')
    if not uploaded or not uploaded.filename:
        flash('يرجى اختيار ملف أولاً.')
        return redirect(url_for('home'))

    original = secure_filename(uploaded.filename)
    ext = Path(original).suffix.lower()
    if direction == 'pdf-to-word' and ext != '.pdf':
        flash('لتحويل PDF إلى Word، يرجى اختيار ملف PDF.')
        return redirect(url_for('home'))
    if direction == 'word-to-pdf' and ext not in ('.docx', '.doc'):
        flash('لتحويل Word إلى PDF، يرجى اختيار ملف DOC أو DOCX.')
        return redirect(url_for('home'))
    if direction not in ('pdf-to-word', 'word-to-pdf'):
        flash('نوع التحويل غير صحيح.')
        return redirect(url_for('home'))

    job = BASE / uuid.uuid4().hex
    job.mkdir(parents=True, exist_ok=True)
    source = job / f'input{ext}'
    uploaded.save(source)
    output = job / ('converted.docx' if direction == 'pdf-to-word' else 'converted.pdf')
    try:
        if direction == 'pdf-to-word':
            converter = Converter(str(source))
            try:
                converter.convert(str(output), start=0, end=None)
            finally:
                converter.close()
            download_name = f'{Path(original).stem}.docx'
        else:
            profile = job / 'lo-profile'
            cmd = [
                'libreoffice', '-env:UserInstallation=file://' + str(profile),
                '--headless', '--convert-to', 'pdf', '--outdir', str(job), str(source)
            ]
            result = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
            generated = job / (source.stem + '.pdf')
            if result.returncode != 0 or not generated.exists():
                raise RuntimeError('تعذر تحويل الملف. تأكدي من أن الملف سليم وغير محمي بكلمة مرور.')
            generated.replace(output)
            download_name = f'{Path(original).stem}.pdf'
        if not output.exists() or output.stat().st_size == 0:
            raise RuntimeError('لم ينتج ملف التحويل. يرجى تجربة ملف آخر.')
        response = send_file(output, as_attachment=True, download_name=download_name)
        @response.call_on_close
        def cleanup():
            import shutil
            shutil.rmtree(job, ignore_errors=True)
        return response
    except subprocess.TimeoutExpired:
        import shutil
        shutil.rmtree(job, ignore_errors=True)
        flash('استغرق التحويل وقتاً أطول من المسموح. جربي ملفاً أصغر.')
    except Exception as exc:
        import shutil
        shutil.rmtree(job, ignore_errors=True)
        app.logger.exception('Conversion failed: %s', exc)
        flash(str(exc) if isinstance(exc, RuntimeError) else 'حدث خطأ أثناء التحويل. تأكدي من سلامة الملف ثم حاولي مجدداً.')
    return redirect(url_for('home'))

@app.errorhandler(413)
def too_large(_error):
    flash('حجم الملف أكبر من 20 ميجابايت.')
    return redirect(url_for('home'))

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT', 10000)))
