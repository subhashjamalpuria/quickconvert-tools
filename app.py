import os, io, re, csv, json, math, shutil, zipfile, tempfile, subprocess, uuid, threading, time
from pathlib import Path
from flask import Flask, render_template, request, send_file, redirect, url_for, flash, g, jsonify
from werkzeug.utils import secure_filename

import fitz  # PyMuPDF
from PIL import Image
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from docx import Document
from openpyxl import Workbook, load_workbook
import pandas as pd
import requests
from urllib.parse import urlparse
from concurrent.futures import ThreadPoolExecutor, as_completed

app = Flask(__name__)
app.secret_key = os.environ.get('SECRET_KEY', 'dev-secret')
BASE = Path(__file__).resolve().parent
MAX_MB = 250
app.config['MAX_CONTENT_LENGTH'] = MAX_MB * 1024 * 1024

JOBS = {}
JOBS_LOCK = threading.Lock()

TOOLS = {
    'compress-pdf': ('Compress PDF', 'PDF'),
    'merge-pdf': ('Merge PDF', 'PDF'),
    'split-pdf': ('Split PDF', 'PDF'),
    'rotate-pdf': ('Rotate PDF', 'PDF'),
    'delete-pages': ('Delete PDF Pages', 'PDF'),
    'extract-pages': ('Extract PDF Pages', 'PDF'),
    'organize-pdf': ('Organize PDF', 'PDF'),
    'number-pages': ('Number Pages', 'PDF'),
    'watermark-pdf': ('Watermark PDF', 'PDF'),
    'crop-pdf': ('Crop PDF', 'PDF'),
    'flatten-pdf': ('Flatten PDF', 'PDF'),
    'protect-pdf': ('Protect PDF', 'PDF'),
    'unlock-pdf': ('Unlock PDF', 'PDF'),
    'pdf-to-jpg': ('PDF to JPG', 'Convert'),
    'jpg-to-pdf': ('JPG/PNG to PDF', 'Convert'),
    'pdf-to-word': ('PDF to Word', 'Convert'),
    'word-to-pdf': ('Word to PDF', 'Convert'),
    'pdf-to-excel': ('PDF to Excel (tables/text)', 'Convert'),
    'excel-to-pdf': ('Excel to PDF', 'Convert'),
    'ppt-to-pdf': ('PPT to PDF', 'Convert'),
    'pdf-to-ppt': ('PDF to PPT (pages as images)', 'Convert'),
    'txt-to-pdf': ('TXT to PDF', 'Convert'),
    'html-to-pdf': ('HTML to PDF', 'Convert'),
    'csv-to-pdf': ('CSV to PDF', 'Convert'),
    'csv-to-excel': ('CSV to Excel', 'Convert'),
    'excel-to-csv': ('Excel to CSV', 'Convert'),
    'images-to-docx': ('Images to DOCX', 'Convert'),
    'url-images': ('Download Images from CSV/Excel URLs', 'Download'),
}


def jobdir():
    d = Path(tempfile.mkdtemp(prefix='quickconvert_'))
    g.job_dir = d
    return d



def save_uploads(files, d):
    out=[]
    for f in files:
        if not f or not f.filename: continue
        p=d/secure_filename(f.filename)
        f.save(p)
        out.append(p)
    return out


def parse_pages(spec, total):
    if not spec:
        return list(range(total))
    selected=[]
    for part in spec.split(','):
        part=part.strip()
        if not part: continue
        if '-' in part:
            a,b=part.split('-',1)
            a=max(1,int(a)); b=min(total,int(b))
            selected.extend(range(a-1,b))
        else:
            n=int(part)
            if 1 <= n <= total: selected.append(n-1)
    seen=[]
    for x in selected:
        if x not in seen: seen.append(x)
    return seen


def libreoffice_convert(src: Path, outdir: Path, fmt='pdf'):
    exe = shutil.which('libreoffice') or shutil.which('soffice')
    if not exe:
        raise RuntimeError('LibreOffice not found. Install LibreOffice and ensure soffice/libreoffice is in PATH.')
    subprocess.run([exe, '--headless', '--convert-to', fmt, '--outdir', str(outdir), str(src)], check=True, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
    candidates=list(outdir.glob(src.stem + '.*'))
    for c in candidates:
        if c.suffix.lower() == '.'+fmt.lower().split(':')[0]:
            return c
    raise RuntimeError('Converted file not found')


def send_path(path: Path, download_name=None):
    path = Path(path)

    if not path.exists():
        raise FileNotFoundError(f'Output file not found: {path.name}')

    file_name = download_name or path.name
    file_data = path.read_bytes()

    stream = io.BytesIO(file_data)
    stream.seek(0)

    job_dir = getattr(g, 'job_dir', None)

    if job_dir:
        try:
            shutil.rmtree(job_dir, ignore_errors=True)
            g.job_dir = None
            print('Temporary files deleted:', job_dir)
        except Exception as e:
            print('Temporary cleanup error:', e)

    return send_file(
        stream,
        as_attachment=True,
        download_name=file_name
    )

@app.route('/')
def home():
    groups={}
    for slug,(name,group) in TOOLS.items():
        groups.setdefault(group,[]).append((slug,name))
    return render_template('index.html', groups=groups)

@app.route('/tool/<slug>', methods=['GET', 'POST'])
def tool(slug):
    if slug not in TOOLS:
        return 'Tool not found', 404

    if request.method == 'GET':
        return render_template(
            'tool.html',
            slug=slug,
            name=TOOLS[slug][0]
        )

    try:
        return process_tool(slug)
    except Exception as e:
        job_dir = getattr(g, 'job_dir', None)

        if job_dir:
            try:
                shutil.rmtree(job_dir, ignore_errors=True)
                g.job_dir = None
                print('Failed job temporary files deleted:', job_dir)
            except Exception as cleanup_error:
                print('Temporary cleanup error:', cleanup_error)

        flash(str(e), 'danger')
        return redirect(url_for('tool', slug=slug))



def set_job_progress(job_id, **kwargs):
    with JOBS_LOCK:
        if job_id not in JOBS:
            JOBS[job_id] = {}
        JOBS[job_id].update(kwargs)


def get_job(job_id):
    with JOBS_LOCK:
        job = JOBS.get(job_id)
        return dict(job) if job else None


def clean_name(value):
    if pd.isna(value):
        return None

    value = str(value).strip()

    if not value or value.lower() in ('nan', 'none', 'null'):
        return None

    if value.endswith('.0'):
        value = value[:-2]

    value = secure_filename(value)
    return value or None


def get_image_extension(url, response):
    ext = os.path.splitext(urlparse(url).path)[1].lower()

    if ext in ('.jpg', '.jpeg', '.png', '.webp', '.gif'):
        return ext

    content_type = response.headers.get('content-type', '').lower()

    if 'png' in content_type:
        return '.png'
    if 'webp' in content_type:
        return '.webp'
    if 'gif' in content_type:
        return '.gif'
    if 'jpeg' in content_type or 'jpg' in content_type:
        return '.jpg'

    return '.jpg'


def load_sheet_safely(src):
    src = Path(src)

    # XLSX files are ZIP containers beginning with PK. Some exports are
    # incorrectly named .csv, so inspect the actual bytes first.
    try:
        with open(src, 'rb') as fh:
            signature = fh.read(4)
    except Exception:
        signature = b''

    if signature[:2] == b'PK':
        return pd.read_excel(src)

    if src.suffix.lower() in ('.xlsx', '.xls', '.xlsm'):
        return pd.read_excel(src)

    if src.suffix.lower() == '.csv':
        try:
            return pd.read_csv(src)
        except Exception:
            return pd.read_excel(src)

    try:
        return pd.read_excel(src)
    except Exception:
        return pd.read_csv(src)


def build_url_image_records(df):
    column_map = {
        str(col).strip().lower(): col
        for col in df.columns
    }

    photo_column = column_map.get('personal photo')
    srn_column = column_map.get('srn')
    username_column = column_map.get('username')

    records = []
    missing = []

    # Preferred behavior:
    # Personal Photo + SRN -> SRN is image name.
    # Personal Photo + username -> username is image name.
    if photo_column:
        for row_no, row in df.iterrows():
            photo_value = row.get(photo_column)

            preferred_name = None

            if srn_column:
                preferred_name = clean_name(row.get(srn_column))

            if not preferred_name and username_column:
                preferred_name = clean_name(row.get(username_column))

            if pd.isna(photo_value) or not str(photo_value).strip():
                if preferred_name:
                    missing.append(preferred_name)
                continue

            urls = re.findall(
                r'https?://[^\s,;]+',
                str(photo_value).strip()
            )

            if not urls:
                if preferred_name:
                    missing.append(preferred_name)
                continue

            for url in urls:
                records.append({
                    'url': url,
                    'name': preferred_name,
                    'row': row_no + 2
                })

        return records, missing

    # If there are exactly 2 columns and one contains URL(s), use the other
    # column value as the file name.
    if len(df.columns) == 2:
        col_a, col_b = df.columns[0], df.columns[1]

        for row_no, row in df.iterrows():
            a = '' if pd.isna(row.get(col_a)) else str(row.get(col_a)).strip()
            b = '' if pd.isna(row.get(col_b)) else str(row.get(col_b)).strip()

            urls_a = re.findall(r'https?://[^\s,;]+', a)
            urls_b = re.findall(r'https?://[^\s,;]+', b)

            if urls_a and not urls_b:
                preferred_name = clean_name(row.get(col_b))
                for url in urls_a:
                    records.append({
                        'url': url,
                        'name': preferred_name,
                        'row': row_no + 2
                    })
                continue

            if urls_b and not urls_a:
                preferred_name = clean_name(row.get(col_a))
                for url in urls_b:
                    records.append({
                        'url': url,
                        'name': preferred_name,
                        'row': row_no + 2
                    })
                continue

    # Fallback: scan every cell and derive image name from URL.
    if not records:
        for row_no, row in df.iterrows():
            for col in df.columns:
                value = row.get(col)

                if pd.isna(value):
                    continue

                urls = re.findall(
                    r'https?://[^\s,;]+',
                    str(value).strip()
                )

                for url in urls:
                    records.append({
                        'url': url,
                        'name': None,
                        'row': row_no + 2
                    })

    return records, missing


def process_url_images_job(job_id, src, d):
    try:
        set_job_progress(
            job_id,
            status='processing',
            message='Reading uploaded file...',
            phase='reading',
            percent=0,
            processed=0
        )

        df = load_sheet_safely(src)

        if df.empty:
            raise ValueError('Uploaded file is empty')

        records, missing = build_url_image_records(df)

        unique_records = []
        seen = set()

        for record in records:
            key = (record['url'], record['name'])
            if key in seen:
                continue
            seen.add(key)
            unique_records.append(record)

        total = len(unique_records)

        if total == 0:
            raise ValueError('No image URL found in uploaded sheet')

        imgdir = d / 'images'
        imgdir.mkdir(parents=True, exist_ok=True)

        failed = []
        used = {}
        downloaded_count = 0
        failed_count = 0

        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=total,
            processed=0,
            downloaded=0,
            failed=0,
            missing=len(dict.fromkeys(missing)),
            percent=0,
            message=f'Processing images... 0 / {total}'
        )

        processed_count = 0
        downloaded_count = 0
        failed_count = 0

        counter_lock = threading.Lock()
        name_lock = threading.Lock()

        MAX_WORKERS = 12

        def download_one_image(index, record):
            url = record['url']
            preferred_name = record['name']

            try:
                response = requests.get(
                    url,
                    timeout=(5, 15),
                    allow_redirects=True
                )

                response.raise_for_status()

                content_type = response.headers.get(
                    'content-type',
                    ''
                ).lower()

                if (
                    'image' not in content_type
                    and not re.search(
                        r'\.(jpg|jpeg|png|webp|gif)(\?|$)',
                        url,
                        re.I
                    )
                ):
                    raise ValueError('Not an image')

                ext = get_image_extension(
                    url,
                    response
                )

                if preferred_name:
                    base = f'{preferred_name}{ext}'
                else:
                    url_name = Path(
                        urlparse(url).path
                    ).name

                    base = secure_filename(
                        url_name
                    )

                    if not base:
                        base = f'image_{index}{ext}'

                    if not os.path.splitext(base)[1]:
                        base += ext

                stem, suffix = os.path.splitext(
                    base
                )

                if not suffix:
                    suffix = ext

                original_base = f'{stem}{suffix}'

                with name_lock:
                    count = used.get(
                        original_base,
                        0
                    )

                    used[original_base] = count + 1

                    if count:
                        base = (
                            f'{stem}_'
                            f'{count + 1}'
                            f'{suffix}'
                        )

                save_path = imgdir / base

                save_path.write_bytes(
                    response.content
                )

                return {
                    'success': True,
                    'name': base,
                    'url': url
                }

            except Exception as e:
                return {
                    'success': False,
                    'name': preferred_name,
                    'url': url,
                    'error': str(e)
                }

        with ThreadPoolExecutor(
            max_workers=MAX_WORKERS
        ) as executor:

            futures = {
                executor.submit(
                    download_one_image,
                    idx,
                    record
                ): record

                for idx, record in enumerate(
                    unique_records,
                    1
                )
            }

            for future in as_completed(futures):
                result = future.result()

                with counter_lock:
                    processed_count += 1

                    if result['success']:
                        downloaded_count += 1
                    else:
                        failed_count += 1

                        failed.append(
                            f"{result['name'] or result['url']} :: "
                            f"{result['error']}"
                        )

                    percent = (
                        round(
                            (
                                processed_count /
                                total
                            ) * 100
                        )
                        if total
                        else 100
                    )

                    set_job_progress(
                        job_id,
                        status='processing',
                        phase='images',
                        total=total,
                        processed=processed_count,
                        downloaded=downloaded_count,
                        failed=failed_count,
                        missing=len(
                            dict.fromkeys(
                                missing
                            )
                        ),
                        percent=percent,
                        message=(
                            f'Processing images... '
                            f'{processed_count} / {total}'
                        )
                    )

        image_files = [
            p for p in imgdir.iterdir()
            if p.is_file()
        ]

        if missing:
            (d / 'missing_images.txt').write_text(
                '\n'.join(dict.fromkeys(missing)),
                encoding='utf-8'
            )

        if failed:
            (d / 'failed_urls.txt').write_text(
                '\n'.join(failed),
                encoding='utf-8'
            )

        summary_file = d / 'download_summary.txt'
        summary_file.write_text(
            '\n'.join([
                f'Total rows: {len(df)}',
                f'URLs found: {total}',
                f'Downloaded: {downloaded_count}',
                f'Missing photo: {len(dict.fromkeys(missing))}',
                f'Failed: {failed_count}',
            ]),
            encoding='utf-8'
        )

        z = d / 'images.zip'

        set_job_progress(
            job_id,
            status='processing',
            phase='zip',
            total=total,
            processed=total,
            downloaded=downloaded_count,
            failed=failed_count,
            missing=len(dict.fromkeys(missing)),
            percent=100,
            message='Creating ZIP...'
        )

        with zipfile.ZipFile(
            z,
            'w',
            zipfile.ZIP_DEFLATED
        ) as zz:
            for p in image_files:
                zz.write(p, arcname=p.name)

            zz.write(
                summary_file,
                arcname='download_summary.txt'
            )

            if missing:
                zz.write(
                    d / 'missing_images.txt',
                    arcname='missing_images.txt'
                )

            if failed:
                zz.write(
                    d / 'failed_urls.txt',
                    arcname='failed_urls.txt'
                )

        set_job_progress(
            job_id,
            status='completed',
            phase='completed',
            total=total,
            processed=total,
            downloaded=downloaded_count,
            failed=failed_count,
            missing=len(dict.fromkeys(missing)),
            percent=100,
            message='Completed',
            zip=str(z)
        )

    except Exception as e:
        try:
            shutil.rmtree(d, ignore_errors=True)
        except Exception:
            pass

        set_job_progress(
            job_id,
            status='failed',
            phase='failed',
            message=str(e),
            percent=0
        )


@app.route('/tool/url-images/start', methods=['POST'])
def url_images_start():
    uploaded_files = request.files.getlist('files')

    if not uploaded_files or not uploaded_files[0].filename:
        return jsonify({
            'error': 'Upload CSV/Excel file'
        }), 400

    job_id = str(uuid.uuid4())
    d = Path(
        tempfile.mkdtemp(
            prefix=f'quickconvert_{job_id}_'
        )
    )

    try:
        files = save_uploads(uploaded_files, d)

        if not files:
            raise ValueError('Upload CSV/Excel file')

        src = files[0]

        set_job_progress(
            job_id,
            status='processing',
            phase='queued',
            total=0,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message='Upload completed',
            dir=str(d),
            zip=None,
            created_at=time.time()
        )

        thread = threading.Thread(
            target=process_url_images_job,
            args=(job_id, src, d),
            daemon=True
        )
        thread.start()

        return jsonify({
            'jobId': job_id
        })

    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        with JOBS_LOCK:
            JOBS.pop(job_id, None)

        return jsonify({
            'error': str(e)
        }), 400


@app.route('/tool/progress/<job_id>', methods=['GET'])
def tool_progress(job_id):
    job = get_job(job_id)

    if not job:
        return jsonify({
            'status': 'not_found',
            'message': 'Job not found'
        }), 404

    return jsonify({
        'status': job.get('status', 'processing'),
        'phase': job.get('phase', ''),
        'total': job.get('total', 0),
        'processed': job.get('processed', 0),
        'downloaded': job.get('downloaded', 0),
        'failed': job.get('failed', 0),
        'missing': job.get('missing', 0),
        'percent': job.get('percent', 0),
        'message': job.get('message', '')
    })


@app.route('/tool/download/<job_id>', methods=['GET'])
def tool_download(job_id):
    job = get_job(job_id)

    if not job:
        return jsonify({
            'error': 'Job not found'
        }), 404

    if job.get('status') != 'completed':
        return jsonify({
            'error': 'Job not completed'
        }), 400

    zip_path = Path(job.get('zip') or '')

    if not zip_path.exists():
        return jsonify({
            'error': 'Download file not found'
        }), 404

    file_data = zip_path.read_bytes()
    stream = io.BytesIO(file_data)
    stream.seek(0)

    job_dir = Path(job.get('dir') or zip_path.parent)

    shutil.rmtree(
        job_dir,
        ignore_errors=True
    )

    with JOBS_LOCK:
        JOBS.pop(job_id, None)

    return send_file(
        stream,
        as_attachment=True,
        download_name='images.zip'
    )


def process_tool(slug):
    d=jobdir()
    files=save_uploads(request.files.getlist('files'), d)
    if slug != 'url-images' and not files:
        raise ValueError('Please choose file(s).')

    if slug=='merge-pdf':
        w=PdfWriter()
        for p in files:
            r=PdfReader(str(p))
            for pg in r.pages: w.add_page(pg)
        out=d/'merged.pdf'; w.write(str(out)); return send_path(out)

    if slug=='split-pdf':
        r=PdfReader(str(files[0])); z=d/'split_pages.zip'
        with zipfile.ZipFile(z,'w',zipfile.ZIP_DEFLATED) as zz:
            for i,pg in enumerate(r.pages,1):
                w=PdfWriter(); w.add_page(pg); p=d/f'page_{i}.pdf'; w.write(str(p)); zz.write(p,p.name)
        return send_path(z)

    if slug=='rotate-pdf':
        angle=int(request.form.get('angle','90')); r=PdfReader(str(files[0])); w=PdfWriter()
        for pg in r.pages: pg.rotate(angle); w.add_page(pg)
        out=d/'rotated.pdf'; w.write(str(out)); return send_path(out)

    if slug in ('delete-pages','extract-pages'):
        r=PdfReader(str(files[0])); selected=parse_pages(request.form.get('pages',''), len(r.pages)); w=PdfWriter()
        if slug=='delete-pages':
            for i,pg in enumerate(r.pages):
                if i not in selected: w.add_page(pg)
            out=d/'pages_deleted.pdf'
        else:
            for i in selected: w.add_page(r.pages[i])
            out=d/'pages_extracted.pdf'
        w.write(str(out)); return send_path(out)

    if slug=='organize-pdf':
        order=request.form.get('pages','')
        r=PdfReader(str(files[0])); selected=parse_pages(order,len(r.pages)); w=PdfWriter()
        for i in selected: w.add_page(r.pages[i])
        out=d/'organized.pdf'; w.write(str(out)); return send_path(out)

    if slug=='protect-pdf':
        pw=request.form.get('password','')
        if not pw: raise ValueError('Password required')
        r=PdfReader(str(files[0])); w=PdfWriter(); [w.add_page(pg) for pg in r.pages]; w.encrypt(pw)
        out=d/'protected.pdf'; w.write(str(out)); return send_path(out)

    if slug=='unlock-pdf':
        pw=request.form.get('password',''); r=PdfReader(str(files[0]))
        if r.is_encrypted:
            ok=r.decrypt(pw)
            if ok==0: raise ValueError('Wrong password')
        w=PdfWriter(); [w.add_page(pg) for pg in r.pages]
        out=d/'unlocked.pdf'; w.write(str(out)); return send_path(out)

    if slug in ('number-pages','watermark-pdf','crop-pdf','flatten-pdf','compress-pdf'):
        doc=fitz.open(str(files[0]))
        if slug=='number-pages':
            for i,page in enumerate(doc,1):
                rect=page.rect
                page.insert_text((rect.width/2-18, rect.height-20), str(i), fontsize=10)
            out=d/'numbered.pdf'; doc.save(out, garbage=4, deflate=True)
        elif slug=='watermark-pdf':
            text=request.form.get('watermark','WATERMARK')
            for page in doc:
                rect=page.rect
                page.insert_text((rect.width*0.2, rect.height*0.5), text, fontsize=36, rotate=45, fill_opacity=0.18)
            out=d/'watermarked.pdf'; doc.save(out, garbage=4, deflate=True)
        elif slug=='crop-pdf':
            margin=float(request.form.get('margin','20'))
            for page in doc:
                r=page.rect; page.set_cropbox(fitz.Rect(r.x0+margin,r.y0+margin,r.x1-margin,r.y1-margin))
            out=d/'cropped.pdf'; doc.save(out, garbage=4, deflate=True)
        elif slug=='flatten-pdf':
            out=d/'flattened.pdf'; doc.save(out, garbage=4, clean=True, deflate=True)
        else:
            out=d/'compressed.pdf'; doc.save(out, garbage=4, clean=True, deflate=True, deflate_images=True, deflate_fonts=True)
        doc.close(); return send_path(out)

    if slug=='pdf-to-jpg':
        doc=fitz.open(str(files[0])); z=d/'pdf_images.zip'
        with zipfile.ZipFile(z,'w',zipfile.ZIP_DEFLATED) as zz:
            for i,page in enumerate(doc,1):
                pix=page.get_pixmap(matrix=fitz.Matrix(2,2), alpha=False)
                p=d/f'page_{i}.jpg'; pix.save(str(p)); zz.write(p,p.name)
        doc.close(); return send_path(z)

    if slug=='jpg-to-pdf':
        imgs=[]
        for p in files:
            im=Image.open(p).convert('RGB'); imgs.append(im)
        out=d/'images.pdf'; imgs[0].save(out, save_all=True, append_images=imgs[1:]); [im.close() for im in imgs]; return send_path(out)

    if slug=='images-to-docx':
        doc=Document()
        for p in files:
            doc.add_picture(str(p), width=None)
            doc.add_paragraph('')
        out=d/'images.docx'; doc.save(out); return send_path(out)

    if slug=='pdf-to-word':
        try:
            from pdf2docx import Converter
        except Exception:
            raise RuntimeError('Install pdf2docx: pip install pdf2docx')
        out=d/'converted.docx'; cv=Converter(str(files[0])); cv.convert(str(out)); cv.close(); return send_path(out)

    if slug=='word-to-pdf':
        out=libreoffice_convert(files[0], d, 'pdf'); return send_path(out,'converted.pdf')

    if slug=='ppt-to-pdf':
        out=libreoffice_convert(files[0], d, 'pdf'); return send_path(out,'converted.pdf')

    if slug=='excel-to-pdf':
        out=libreoffice_convert(files[0], d, 'pdf'); return send_path(out,'converted.pdf')

    if slug=='pdf-to-ppt':
        try:
            from pptx import Presentation
            from pptx.util import Inches
        except Exception:
            raise RuntimeError('Install python-pptx')
        pdf=fitz.open(str(files[0])); prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
        blank=prs.slide_layouts[6]
        for i,page in enumerate(pdf):
            pix=page.get_pixmap(matrix=fitz.Matrix(1.5,1.5), alpha=False); img=d/f'p{i+1}.png'; pix.save(str(img))
            slide=prs.slides.add_slide(blank); slide.shapes.add_picture(str(img),0,0,width=prs.slide_width,height=prs.slide_height)
        out=d/'converted.pptx'; prs.save(out); pdf.close(); return send_path(out)

    if slug=='pdf-to-excel':
        doc=fitz.open(str(files[0])); rows=[]
        for i,page in enumerate(doc,1):
            text=page.get_text('text')
            for line in text.splitlines(): rows.append({'page':i,'text':line})
        out=d/'converted.xlsx'; pd.DataFrame(rows).to_excel(out,index=False); doc.close(); return send_path(out)

    if slug=='txt-to-pdf':
        text=files[0].read_text(errors='ignore'); out=d/'converted.pdf'; c=canvas.Canvas(str(out), pagesize=A4); w,h=A4; y=h-40
        for line in text.splitlines() or ['']:
            for chunk in [line[i:i+100] for i in range(0,max(len(line),1),100)]:
                c.drawString(40,y,chunk); y-=14
                if y<40: c.showPage(); y=h-40
        c.save(); return send_path(out)

    if slug=='html-to-pdf':
        html=files[0].read_text(errors='ignore')
        text=re.sub('<[^<]+?>',' ',html); text=re.sub(r'\s+',' ',text)
        tmp=d/'tmp.txt'; tmp.write_text(text); files=[tmp]
        text=tmp.read_text(); out=d/'converted.pdf'; c=canvas.Canvas(str(out), pagesize=A4); w,h=A4; y=h-40
        for chunk in [text[i:i+100] for i in range(0,len(text),100)]:
            c.drawString(40,y,chunk); y-=14
            if y<40: c.showPage(); y=h-40
        c.save(); return send_path(out)

    if slug=='csv-to-pdf':
        df=pd.read_csv(files[0]); out=d/'converted.pdf'; c=canvas.Canvas(str(out), pagesize=A4); w,h=A4; y=h-40
        c.setFont('Helvetica',8)
        headers=' | '.join(map(str,df.columns)); c.drawString(30,y,headers[:130]); y-=14
        for _,row in df.iterrows():
            line=' | '.join(str(x) for x in row.tolist())
            c.drawString(30,y,line[:130]); y-=12
            if y<30: c.showPage(); c.setFont('Helvetica',8); y=h-40
        c.save(); return send_path(out)

    if slug=='csv-to-excel':
        df=pd.read_csv(files[0]); out=d/'converted.xlsx'; df.to_excel(out,index=False); return send_path(out)

    if slug=='excel-to-csv':
        df=pd.read_excel(files[0]); out=d/'converted.csv'; df.to_csv(out,index=False); return send_path(out)

    if slug == 'url-images':
        raise ValueError('Use the URL image progress endpoint from this page.')

    raise ValueError('Tool not implemented')

if __name__=='__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT','5000')), debug=True)
