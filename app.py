import os, io, re, csv, json, math, shutil, zipfile, tempfile, subprocess, uuid, threading, time
from pathlib import Path
from flask import Flask, render_template, request, send_file, redirect, url_for, flash, g, jsonify
from werkzeug.utils import secure_filename

import fitz  # PyMuPDF
from PIL import Image, ImageOps, ImageFilter
from pypdf import PdfReader, PdfWriter
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader
from docx import Document
from openpyxl import Workbook, load_workbook
import pandas as pd
import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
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
    'face': ('Face Crop & Compress (400×400)', 'Image'),
    'compress-image': ('Image Compressor (Target KB)', 'Image'),
    'remove-watermark-image': ('Remove Watermark (Image)', 'Image'),
    'resize-image': ('Bulk Resize & Convert Images', 'Image'),
    'remove-watermark-video': ('Remove Watermark (Video)', 'Video'),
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


def build_fast_session(pool_size=32):
    session = requests.Session()
    retry = Retry(
        total=2,
        connect=2,
        read=2,
        backoff_factor=0.35,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=['GET'],
        raise_on_status=False,
    )
    adapter = HTTPAdapter(
        pool_connections=pool_size,
        pool_maxsize=pool_size,
        max_retries=retry,
    )
    session.mount('http://', adapter)
    session.mount('https://', adapter)
    session.headers.update({
        'User-Agent': 'Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36',
        'Accept': 'image/avif,image/webp,image/apng,image/*,*/*;q=0.8',
    })
    return session


def process_url_images_job(job_id, src, d):
    start_ts = time.time()
    session = None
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

        # failed = []
        failed = []
        used = {}
        missing_unique = list(dict.fromkeys(missing))

        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=total,
            processed=0,
            downloaded=0,
            failed=0,
            missing=len(missing_unique),
            percent=0,
            message=f'Downloading images... 0 / {total}'
        )

        processed_count = 0
        downloaded_count = 0
        failed_count = 0

        counter_lock = threading.Lock()
        name_lock = threading.Lock()

        MAX_WORKERS = 24
        session = build_fast_session(pool_size=MAX_WORKERS + 8)

        def download_one_image(index, record):
            url = record['url']
            preferred_name = record['name']

            try:
                with session.get(
                    url,
                    timeout=(4, 15),
                    allow_redirects=True,
                    stream=True
                ) as response:
                    response.raise_for_status()

                    content_type = response.headers.get('content-type', '').lower()
                    if (
                        content_type
                        and 'text/html' in content_type
                        and not re.search(r'\.(jpg|jpeg|png|webp|gif)(\?|$)', url, re.I)
                    ):
                        raise ValueError('URL returned HTML instead of an image')

                    ext = get_image_extension(url, response)

                    if preferred_name:
                        base = f'{preferred_name}{ext}'
                    else:
                        url_name = Path(urlparse(url).path).name
                        base = secure_filename(url_name)
                        if not base:
                            base = f'image_{index}{ext}'
                        if not os.path.splitext(base)[1]:
                            base += ext

                    stem, suffix = os.path.splitext(base)
                    if not suffix:
                        suffix = ext

                    original_base = f'{stem}{suffix}'

                    with name_lock:
                        count = used.get(original_base, 0)
                        used[original_base] = count + 1
                        if count:
                            base = f'{stem}_{count + 1}{suffix}'

                    save_path = imgdir / base
                    bytes_written = 0
                    with open(save_path, 'wb') as fh:
                        for chunk in response.iter_content(chunk_size=65536):
                            if chunk:
                                fh.write(chunk)
                                bytes_written += len(chunk)

                    if bytes_written == 0:
                        save_path.unlink(missing_ok=True)
                        raise ValueError('Empty response')

                    return {'success': True, 'name': base, 'url': url}

            except Exception as e:
                return {
                    'success': False,
                    'name': preferred_name,
                    'url': url,
                    'error': str(e)
                }

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as executor:
            futures = [
                executor.submit(download_one_image, idx, record)
                for idx, record in enumerate(unique_records, 1)
            ]

            for future in as_completed(futures):
                result = future.result()

                with counter_lock:
                    processed_count += 1

                    if result['success']:
                        downloaded_count += 1
                    else:
                        failed_count += 1
                        failed.append(
                            f"{result['name'] or result['url']} :: {result['error']}"
                        )

                    percent = round((processed_count / total) * 100) if total else 100
                    set_job_progress(
                        job_id,
                        status='processing',
                        phase='images',
                        total=total,
                        processed=processed_count,
                        downloaded=downloaded_count,
                        failed=failed_count,
                        missing=len(missing_unique),
                        percent=percent,
                        message=f'Downloading images... {processed_count} / {total}'
                    )

        elapsed = round(time.time() - start_ts, 1)
        image_files = [p for p in imgdir.iterdir() if p.is_file()]

        if missing_unique:
            (d / 'missing_images.txt').write_text('\n'.join(missing_unique), encoding='utf-8')

        if failed:
            (d / 'failed_urls.txt').write_text('\n'.join(failed), encoding='utf-8')

        summary_file = d / 'download_summary.txt'
        summary_file.write_text(
            '\n'.join([
                f'Total rows: {len(df)}',
                f'URLs found: {total}',
                f'Downloaded: {downloaded_count}',
                f'Missing photo: {len(missing_unique)}',
                f'Failed: {failed_count}',
                f'Time taken: {elapsed} sec',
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
            missing=len(missing_unique),
            percent=100,
            message='Creating ZIP...'
        )

        with zipfile.ZipFile(z, 'w', zipfile.ZIP_STORED) as zz:
            for p in image_files:
                zz.write(p, arcname=p.name)
            zz.write(summary_file, arcname='download_summary.txt')
            if missing_unique:
                zz.write(d / 'missing_images.txt', arcname='missing_images.txt')
            if failed:
                zz.write(d / 'failed_urls.txt', arcname='failed_urls.txt')

        set_job_progress(
            job_id,
            status='completed',
            phase='completed',
            total=total,
            processed=total,
            downloaded=downloaded_count,
            failed=failed_count,
            missing=len(missing_unique),
            percent=100,
            message=f'Completed in {elapsed}s',
            zip=str(z),
            download_name='images.zip'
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
    finally:
        if session is not None:
            try:
                session.close()
            except Exception:
                pass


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

    download_name = job.get('download_name') or 'images.zip'
    job_dir = Path(job.get('dir') or zip_path.parent)

    with JOBS_LOCK:
        JOBS.pop(job_id, None)

    resp = send_file(
        zip_path,
        as_attachment=True,
        download_name=download_name
    )

    def _cleanup_job_dir():
        try:
            shutil.rmtree(job_dir, ignore_errors=True)
        except Exception:
            pass

    resp.call_on_close(_cleanup_job_dir)
    return resp


IMAGE_EXTENSIONS = {'.jpg', '.jpeg', '.png', '.webp', '.bmp', '.tif', '.tiff'}


def collect_input_images(uploaded_files, d):
    extract_dir = d / 'input_extracted'
    upload_dir = d / 'input_uploads'
    extract_dir.mkdir(parents=True, exist_ok=True)
    upload_dir.mkdir(parents=True, exist_ok=True)

    images = []
    used_names = {}

    def unique_out_stem(raw_name):
        stem = Path(raw_name).stem
        safe_stem = secure_filename(stem) or 'image'
        count = used_names.get(safe_stem, 0)
        used_names[safe_stem] = count + 1
        if count:
            return f'{safe_stem}_{count + 1}'
        return safe_stem

    for f in uploaded_files:
        if not f or not f.filename:
            continue

        original_name = Path(f.filename).name
        safe_name = secure_filename(original_name)
        if not safe_name:
            continue

        ext = Path(safe_name).suffix.lower()
        if ext == '.zip':
            zip_path = upload_dir / f'{uuid.uuid4().hex}_{safe_name}'
            f.save(zip_path)
            with zipfile.ZipFile(zip_path, 'r') as zf:
                for info in zf.infolist():
                    if info.is_dir():
                        continue
                    member_name = info.filename
                    if '__MACOSX' in member_name or Path(member_name).name.startswith('._'):
                        continue
                    m_ext = Path(member_name).suffix.lower()
                    if m_ext not in IMAGE_EXTENSIONS:
                        continue
                    target_name = f'{uuid.uuid4().hex}_{secure_filename(Path(member_name).name) or "image" + m_ext}'
                    target_path = extract_dir / target_name
                    with zf.open(info) as src_fh, open(target_path, 'wb') as dst_fh:
                        shutil.copyfileobj(src_fh, dst_fh)
                    images.append((target_path, unique_out_stem(Path(member_name).name)))
        elif ext in IMAGE_EXTENSIONS:
            target_name = f'{uuid.uuid4().hex}_{safe_name}'
            target_path = upload_dir / target_name
            f.save(target_path)
            images.append((target_path, unique_out_stem(original_name)))

    return images


def prepare_rgb_image(im):
    im = ImageOps.exif_transpose(im)
    if im.mode in ('RGBA', 'LA', 'PA'):
        bg = Image.new('RGB', im.size, (255, 255, 255))
        alpha = im.split()[-1]
        bg.paste(im.convert('RGB'), mask=alpha)
        return bg
    if im.mode == 'P':
        if 'transparency' in im.info:
            rgba = im.convert('RGBA')
            bg = Image.new('RGB', rgba.size, (255, 255, 255))
            bg.paste(rgba.convert('RGB'), mask=rgba.split()[-1])
            return bg
        return im.convert('RGB')
    if im.mode != 'RGB':
        return im.convert('RGB')
    return im


def encode_jpeg_bytes(im, quality):
    buf = io.BytesIO()
    im.save(buf, format='JPEG', quality=int(quality), optimize=True, progressive=True)
    return buf.getvalue()


def compress_pil_to_max_kb(im, max_kb, out_path, default_quality=88):
    work = im
    if not max_kb or max_kb <= 0:
        data = encode_jpeg_bytes(work, default_quality)
        Path(out_path).write_bytes(data)
        return len(data), work.width, work.height, default_quality

    target_bytes = int(max_kb * 1024)

    def best_quality_under_target(img, min_q=15, max_q=95):
        low_data = encode_jpeg_bytes(img, min_q)
        if len(low_data) > target_bytes:
            return None, min_q
        best_data = low_data
        best_q = min_q
        lo, hi = min_q + 1, max_q
        while lo <= hi:
            mid = (lo + hi) // 2
            data = encode_jpeg_bytes(img, mid)
            if len(data) <= target_bytes:
                best_data = data
                best_q = mid
                lo = mid + 1
            else:
                hi = mid - 1
        return best_data, best_q

    data, used_q = best_quality_under_target(work, min_q=15, max_q=95)
    if data is not None:
        Path(out_path).write_bytes(data)
        return len(data), work.width, work.height, used_q

    # Progressively resize down if quality alone cannot reach target KB
    cur = work
    while cur.width > 64 and cur.height > 64:
        new_w = max(64, int(cur.width * 0.85))
        new_h = max(64, int(cur.height * 0.85))
        if new_w == cur.width and new_h == cur.height:
            break
        cur = work.resize((new_w, new_h), Image.Resampling.LANCZOS)
        data, used_q = best_quality_under_target(cur, min_q=12, max_q=85)
        if data is not None:
            Path(out_path).write_bytes(data)
            return len(data), cur.width, cur.height, used_q

    # Final fallback for very small target KB
    for q in (10, 7, 5):
        data = encode_jpeg_bytes(cur, q)
        if len(data) <= target_bytes:
            Path(out_path).write_bytes(data)
            return len(data), cur.width, cur.height, q

    while cur.width > 32 and cur.height > 32:
        cur = cur.resize((max(32, int(cur.width * 0.8)), max(32, int(cur.height * 0.8))), Image.Resampling.LANCZOS)
        data = encode_jpeg_bytes(cur, 5)
        if len(data) <= target_bytes:
            Path(out_path).write_bytes(data)
            return len(data), cur.width, cur.height, 5

    data = encode_jpeg_bytes(cur, 5)
    Path(out_path).write_bytes(data)
    return len(data), cur.width, cur.height, 5


def crop_to_aspect_box(im, cx, cy, box_w, box_h, target_w, target_h):
    img_w, img_h = im.size
    box_w = min(box_w, img_w)
    box_h = min(box_h, img_h)

    x1 = cx - box_w / 2.0
    y1 = cy - box_h / 2.0
    x2 = x1 + box_w
    y2 = y1 + box_h

    if x1 < 0:
        x2 -= x1
        x1 = 0
    if x2 > img_w:
        x1 -= (x2 - img_w)
        x2 = img_w
    if y1 < 0:
        y2 -= y1
        y1 = 0
    if y2 > img_h:
        y1 -= (y2 - img_h)
        y2 = img_h

    x1 = max(0, int(round(x1)))
    y1 = max(0, int(round(y1)))
    x2 = min(img_w, int(round(x2)))
    y2 = min(img_h, int(round(y2)))

    cropped = im.crop((x1, y1, max(x1 + 1, x2), max(y1 + 1, y2)))
    return cropped.resize((target_w, target_h), Image.Resampling.LANCZOS)


def detect_and_crop_face(im, target_w=400, target_h=400, padding_pct=35, manual_crop=None):
    img_w, img_h = im.size
    aspect = target_w / float(target_h)

    if manual_crop is not None:
        rx, ry, rw, rh = manual_crop
        x1 = max(0, int(round(rx * img_w)))
        y1 = max(0, int(round(ry * img_h)))
        x2 = min(img_w, int(round((rx + rw) * img_w)))
        y2 = min(img_h, int(round((ry + rh) * img_h)))
        if x2 > x1 + 4 and y2 > y1 + 4:
            cropped = im.crop((x1, y1, x2, y2)).resize((target_w, target_h), Image.Resampling.LANCZOS)
            return cropped, True, 'manual'

    detected = False
    face_box = None
    try:
        import cv2
        import numpy as np

        arr = np.array(im)
        gray = cv2.cvtColor(arr, cv2.COLOR_RGB2GRAY)
        gray = cv2.equalizeHist(gray)
        cascade_path = cv2.data.haarcascades + 'haarcascade_frontalface_default.xml'
        cascade = cv2.CascadeClassifier(cascade_path)

        min_dim = max(30, int(min(img_w, img_h) * 0.12))
        faces = cascade.detectMultiScale(
            gray,
            scaleFactor=1.1,
            minNeighbors=5,
            minSize=(min_dim, min_dim)
        )
        if len(faces) > 0:
            face_box = max(faces, key=lambda b: b[2] * b[3])
            detected = True
    except Exception:
        detected = False

    if detected and face_box is not None:
        fx, fy, fw, fh = [float(v) for v in face_box]
        pad = max(0.0, float(padding_pct) / 100.0)
        # Slightly more headroom above the face so hair fits cleanly
        cx = fx + fw / 2.0
        cy = fy + fh * 0.45
        desired_w = fw * (1.0 + pad * 2.0)
        desired_h = fh * (1.0 + pad * 2.2)

        if desired_w / desired_h > aspect:
            box_w = desired_w
            box_h = box_w / aspect
        else:
            box_h = desired_h
            box_w = box_h * aspect

        if box_w > img_w:
            box_w = img_w
            box_h = box_w / aspect
        if box_h > img_h:
            box_h = img_h
            box_w = box_h * aspect

        return crop_to_aspect_box(im, cx, cy, box_w, box_h, target_w, target_h), True, 'detected'

    # Smart portrait fallback: upper-center crop so head is not cut off
    if img_w / float(img_h) > aspect:
        box_h = img_h
        box_w = box_h * aspect
        cx = img_w / 2.0
        cy = img_h / 2.0
    else:
        box_w = img_w
        box_h = box_w / aspect
        cx = img_w / 2.0
        cy = box_h / 2.0 + (img_h - box_h) * 0.15

    return crop_to_aspect_box(im, cx, cy, box_w, box_h, target_w, target_h), False, 'fallback'


def process_face_job(job_id, images, d, target_w, target_h, padding_pct, max_kb, manual_crop):
    try:
        total = len(images)
        if total == 0:
            raise ValueError('No valid image files found.')

        outdir = d / 'face_images'
        outdir.mkdir(parents=True, exist_ok=True)

        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=total,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message=f'Processing face crops... 0 / {total}'
        )

        processed_count = 0
        detected_count = 0
        fallback_count = 0
        failed_count = 0
        summary_lines = [
            f'Target Size: {target_w}x{target_h} px',
            f'Padding: {padding_pct}%',
            f'Max KB: {max_kb if max_kb else "No limit"}',
            ''
        ]
        output_files = []

        for src_path, out_stem in images:
            try:
                with Image.open(src_path) as raw_im:
                    rgb_im = prepare_rgb_image(raw_im)
                    cropped, found_face, mode = detect_and_crop_face(
                        rgb_im,
                        target_w=target_w,
                        target_h=target_h,
                        padding_pct=padding_pct,
                        manual_crop=manual_crop if total == 1 else None
                    )
                    out_path = outdir / f'{out_stem}.jpg'
                    size_bytes, w, h, q = compress_pil_to_max_kb(cropped, max_kb, out_path, default_quality=90)
                    output_files.append(out_path)
                    if found_face:
                        detected_count += 1
                    else:
                        fallback_count += 1
                    summary_lines.append(
                        f'{out_stem}.jpg | {mode} | {w}x{h} | {round(size_bytes / 1024, 1)} KB | q={q}'
                    )
            except Exception as e:
                failed_count += 1
                summary_lines.append(f'{out_stem} | FAILED | {e}')

            processed_count += 1
            percent = round((processed_count / total) * 100) if total else 100
            set_job_progress(
                job_id,
                status='processing',
                phase='images',
                total=total,
                processed=processed_count,
                downloaded=detected_count,
                failed=failed_count,
                missing=fallback_count,
                percent=percent,
                message=f'Processing face crops... {processed_count} / {total}'
            )

        if not output_files:
            raise ValueError('Could not process any image.')

        if len(output_files) == 1:
            single_out = output_files[0]
            set_job_progress(
                job_id,
                status='completed',
                phase='completed',
                total=total,
                processed=processed_count,
                downloaded=detected_count,
                failed=failed_count,
                missing=fallback_count,
                percent=100,
                message='Completed',
                zip=str(single_out),
                download_name=single_out.name
            )
            return

        summary_file = d / 'face_summary.txt'
        summary_file.write_text('\n'.join(summary_lines), encoding='utf-8')

        z = d / 'face_images.zip'
        set_job_progress(
            job_id,
            status='processing',
            phase='zip',
            total=total,
            processed=total,
            downloaded=detected_count,
            failed=failed_count,
            missing=fallback_count,
            percent=100,
            message='Creating ZIP...'
        )

        with zipfile.ZipFile(z, 'w', zipfile.ZIP_STORED) as zz:
            for p in output_files:
                zz.write(p, arcname=p.name)
            zz.write(summary_file, arcname='face_summary.txt')

        set_job_progress(
            job_id,
            status='completed',
            phase='completed',
            total=total,
            processed=total,
            downloaded=detected_count,
            failed=failed_count,
            missing=fallback_count,
            percent=100,
            message='Completed',
            zip=str(z),
            download_name='face_images.zip'
        )
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        set_job_progress(
            job_id,
            status='failed',
            phase='failed',
            message=str(e),
            percent=0
        )


def process_compress_image_job(job_id, images, d, max_kb):
    try:
        total = len(images)
        if total == 0:
            raise ValueError('No valid image files found.')

        outdir = d / 'compressed_images'
        outdir.mkdir(parents=True, exist_ok=True)

        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=total,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message=f'Compressing images... 0 / {total}'
        )

        processed_count = 0
        ok_count = 0
        under_target_count = 0
        failed_count = 0
        summary_lines = [
            f'Target Max Size: {max_kb} KB',
            ''
        ]
        output_files = []

        for src_path, out_stem in images:
            try:
                orig_kb = round(src_path.stat().st_size / 1024, 1)
                with Image.open(src_path) as raw_im:
                    rgb_im = prepare_rgb_image(raw_im)
                    out_path = outdir / f'{out_stem}.jpg'
                    size_bytes, w, h, q = compress_pil_to_max_kb(rgb_im, max_kb, out_path)
                    new_kb = round(size_bytes / 1024, 1)
                    output_files.append(out_path)
                    ok_count += 1
                    if size_bytes <= int(max_kb * 1024):
                        under_target_count += 1
                    summary_lines.append(
                        f'{out_stem}.jpg | {orig_kb} KB -> {new_kb} KB | {w}x{h} | q={q}'
                    )
            except Exception as e:
                failed_count += 1
                summary_lines.append(f'{out_stem} | FAILED | {e}')

            processed_count += 1
            percent = round((processed_count / total) * 100) if total else 100
            set_job_progress(
                job_id,
                status='processing',
                phase='images',
                total=total,
                processed=processed_count,
                downloaded=ok_count,
                failed=failed_count,
                missing=under_target_count,
                percent=percent,
                message=f'Compressing images... {processed_count} / {total}'
            )

        if not output_files:
            raise ValueError('Could not compress any image.')

        if len(output_files) == 1:
            single_out = output_files[0]
            set_job_progress(
                job_id,
                status='completed',
                phase='completed',
                total=total,
                processed=processed_count,
                downloaded=ok_count,
                failed=failed_count,
                missing=under_target_count,
                percent=100,
                message='Completed',
                zip=str(single_out),
                download_name=single_out.name
            )
            return

        summary_file = d / 'compress_summary.txt'
        summary_file.write_text('\n'.join(summary_lines), encoding='utf-8')

        z = d / 'compressed_images.zip'
        set_job_progress(
            job_id,
            status='processing',
            phase='zip',
            total=total,
            processed=total,
            downloaded=ok_count,
            failed=failed_count,
            missing=under_target_count,
            percent=100,
            message='Creating ZIP...'
        )

        with zipfile.ZipFile(z, 'w', zipfile.ZIP_STORED) as zz:
            for p in output_files:
                zz.write(p, arcname=p.name)
            zz.write(summary_file, arcname='compress_summary.txt')

        set_job_progress(
            job_id,
            status='completed',
            phase='completed',
            total=total,
            processed=total,
            downloaded=ok_count,
            failed=failed_count,
            missing=under_target_count,
            percent=100,
            message='Completed',
            zip=str(z),
            download_name='compressed_images.zip'
        )
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        set_job_progress(
            job_id,
            status='failed',
            phase='failed',
            message=str(e),
            percent=0
        )


@app.route('/tool/face/start', methods=['POST'])
def face_start():
    uploaded_files = request.files.getlist('files')
    if not uploaded_files or not any(f.filename for f in uploaded_files):
        return jsonify({'error': 'Upload image(s), folder, or ZIP file'}), 400

    try:
        target_w = max(50, min(2000, int(request.form.get('width', '400') or 400)))
        target_h = max(50, min(2000, int(request.form.get('height', '400') or 400)))
        padding_pct = max(0, min(120, int(request.form.get('padding', '35') or 35)))
        raw_max_kb = (request.form.get('max_kb') or '').strip()
        max_kb = float(raw_max_kb) if raw_max_kb else None
        if max_kb is not None and max_kb < 5:
            return jsonify({'error': 'Max KB must be at least 5 KB'}), 400

        manual_crop = None
        crop_mode = request.form.get('crop_mode', 'auto')
        if crop_mode == 'manual':
            rx = float(request.form.get('crop_x', '0'))
            ry = float(request.form.get('crop_y', '0'))
            rw = float(request.form.get('crop_w', '1'))
            rh = float(request.form.get('crop_h', '1'))
            manual_crop = (rx, ry, rw, rh)
    except ValueError:
        return jsonify({'error': 'Invalid width, height, padding, or KB value'}), 400

    job_id = str(uuid.uuid4())
    d = Path(tempfile.mkdtemp(prefix=f'quickconvert_{job_id}_'))

    try:
        images = collect_input_images(uploaded_files, d)
        if not images:
            raise ValueError('No supported images found in upload (JPG, PNG, WEBP, BMP, ZIP).')

        set_job_progress(
            job_id,
            status='processing',
            phase='queued',
            total=len(images),
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message='Upload completed',
            dir=str(d),
            zip=None,
            download_name='face_images.zip',
            created_at=time.time()
        )

        thread = threading.Thread(
            target=process_face_job,
            args=(job_id, images, d, target_w, target_h, padding_pct, max_kb, manual_crop),
            daemon=True
        )
        thread.start()

        return jsonify({
            'jobId': job_id,
            'downloadName': f'{images[0][1]}.jpg' if len(images) == 1 else 'face_images.zip'
        })
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        with JOBS_LOCK:
            JOBS.pop(job_id, None)
        return jsonify({'error': str(e)}), 400


@app.route('/tool/compress-image/start', methods=['POST'])
def compress_image_start():
    uploaded_files = request.files.getlist('files')
    if not uploaded_files or not any(f.filename for f in uploaded_files):
        return jsonify({'error': 'Upload image(s), folder, or ZIP file'}), 400

    try:
        raw_max_kb = (request.form.get('max_kb') or '50').strip()
        max_kb = float(raw_max_kb)
        if max_kb < 5:
            return jsonify({'error': 'Target Max KB must be at least 5 KB'}), 400
    except ValueError:
        return jsonify({'error': 'Invalid KB value'}), 400

    job_id = str(uuid.uuid4())
    d = Path(tempfile.mkdtemp(prefix=f'quickconvert_{job_id}_'))

    try:
        images = collect_input_images(uploaded_files, d)
        if not images:
            raise ValueError('No supported images found in upload (JPG, PNG, WEBP, BMP, ZIP).')

        set_job_progress(
            job_id,
            status='processing',
            phase='queued',
            total=len(images),
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message='Upload completed',
            dir=str(d),
            zip=None,
            download_name='compressed_images.zip',
            created_at=time.time()
        )

        thread = threading.Thread(
            target=process_compress_image_job,
            args=(job_id, images, d, max_kb),
            daemon=True
        )
        thread.start()

        return jsonify({
            'jobId': job_id,
            'downloadName': f'{images[0][1]}.jpg' if len(images) == 1 else 'compressed_images.zip'
        })
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        with JOBS_LOCK:
            JOBS.pop(job_id, None)
        return jsonify({'error': str(e)}), 400


VIDEO_EXTENSIONS = {'.mp4', '.mov', '.avi', '.mkv', '.webm', '.m4v'}


def resolve_watermark_box(form, img_w, img_h):
    preset = (form.get('wm_preset') or 'custom').strip().lower()
    if preset == 'bottom-right':
        rx, ry, rw, rh = 0.72, 0.84, 0.26, 0.14
    elif preset == 'bottom-left':
        rx, ry, rw, rh = 0.02, 0.84, 0.26, 0.14
    elif preset == 'top-right':
        rx, ry, rw, rh = 0.72, 0.02, 0.26, 0.14
    elif preset == 'top-left':
        rx, ry, rw, rh = 0.02, 0.02, 0.26, 0.14
    else:
        rx = float(form.get('wm_x', '0.72') or 0.72)
        ry = float(form.get('wm_y', '0.84') or 0.84)
        rw = float(form.get('wm_w', '0.25') or 0.25)
        rh = float(form.get('wm_h', '0.13') or 0.13)

    x = max(0, min(img_w - 2, int(round(rx * img_w))))
    y = max(0, min(img_h - 2, int(round(ry * img_h))))
    w = max(2, min(img_w - x, int(round(rw * img_w))))
    h = max(2, min(img_h - y, int(round(rh * img_h))))
    return x, y, w, h


def remove_watermark_from_pil(im, box, radius=5):
    x, y, w, h = box
    try:
        import cv2
        import numpy as np

        arr = np.array(im)
        bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)
        mask = np.zeros(bgr.shape[:2], dtype=np.uint8)
        pad = 2
        x1 = max(0, x - pad)
        y1 = max(0, y - pad)
        x2 = min(bgr.shape[1], x + w + pad)
        y2 = min(bgr.shape[0], y + h + pad)
        mask[y1:y2, x1:x2] = 255
        inpainted = cv2.inpaint(bgr, mask, max(1, min(15, int(radius))), cv2.INPAINT_TELEA)
        rgb = cv2.cvtColor(inpainted, cv2.COLOR_BGR2RGB)
        return Image.fromarray(rgb), 'inpaint'
    except Exception:
        # Smooth local blur fallback when OpenCV is not installed
        out = im.copy()
        region = out.crop((x, y, x + w, y + h))
        blurred = region.filter(ImageFilter.GaussianBlur(radius=max(4, min(18, int(radius) * 2))))
        out.paste(blurred, (x, y))
        return out, 'blur-fallback'


def process_remove_watermark_image_job(job_id, images, d, form_params, radius):
    try:
        total = len(images)
        if total == 0:
            raise ValueError('No valid image files found.')

        outdir = d / 'clean_images'
        outdir.mkdir(parents=True, exist_ok=True)

        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=total,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message=f'Removing watermarks... 0 / {total}'
        )

        processed_count = 0
        ok_count = 0
        fallback_count = 0
        failed_count = 0
        summary_lines = [f'Inpaint radius: {radius}', '']
        output_files = []

        for src_path, out_stem in images:
            try:
                with Image.open(src_path) as raw_im:
                    rgb_im = prepare_rgb_image(raw_im)
                    box = resolve_watermark_box(form_params, rgb_im.width, rgb_im.height)
                    cleaned, method = remove_watermark_from_pil(rgb_im, box, radius=radius)
                    out_path = outdir / f'{out_stem}.jpg'
                    cleaned.save(out_path, format='JPEG', quality=92, optimize=True)
                    output_files.append(out_path)
                    ok_count += 1
                    if method != 'inpaint':
                        fallback_count += 1
                    summary_lines.append(
                        f'{out_stem}.jpg | {method} | box={box[0]},{box[1]},{box[2]}x{box[3]}'
                    )
            except Exception as e:
                failed_count += 1
                summary_lines.append(f'{out_stem} | FAILED | {e}')

            processed_count += 1
            percent = round((processed_count / total) * 100) if total else 100
            set_job_progress(
                job_id,
                status='processing',
                phase='images',
                total=total,
                processed=processed_count,
                downloaded=ok_count,
                failed=failed_count,
                missing=fallback_count,
                percent=percent,
                message=f'Removing watermarks... {processed_count} / {total}'
            )

        if not output_files:
            raise ValueError('Could not process any image.')

        if len(output_files) == 1:
            single_out = output_files[0]
            set_job_progress(
                job_id,
                status='completed',
                phase='completed',
                total=total,
                processed=processed_count,
                downloaded=ok_count,
                failed=failed_count,
                missing=fallback_count,
                percent=100,
                message='Completed',
                zip=str(single_out),
                download_name=single_out.name
            )
            return

        summary_file = d / 'watermark_summary.txt'
        summary_file.write_text('\n'.join(summary_lines), encoding='utf-8')
        z = d / 'watermark_removed_images.zip'
        set_job_progress(
            job_id,
            status='processing',
            phase='zip',
            total=total,
            processed=total,
            downloaded=ok_count,
            failed=failed_count,
            missing=fallback_count,
            percent=100,
            message='Creating ZIP...'
        )
        with zipfile.ZipFile(z, 'w', zipfile.ZIP_STORED) as zz:
            for p in output_files:
                zz.write(p, arcname=p.name)
            zz.write(summary_file, arcname='watermark_summary.txt')

        set_job_progress(
            job_id,
            status='completed',
            phase='completed',
            total=total,
            processed=total,
            downloaded=ok_count,
            failed=failed_count,
            missing=fallback_count,
            percent=100,
            message='Completed',
            zip=str(z),
            download_name='watermark_removed_images.zip'
        )
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        set_job_progress(job_id, status='failed', phase='failed', message=str(e), percent=0)


@app.route('/tool/remove-watermark-image/start', methods=['POST'])
def remove_watermark_image_start():
    uploaded_files = request.files.getlist('files')
    if not uploaded_files or not any(f.filename for f in uploaded_files):
        return jsonify({'error': 'Upload image(s), folder, or ZIP file'}), 400

    try:
        radius = max(1, min(15, int(request.form.get('radius', '5') or 5)))
        form_params = {
            'wm_preset': request.form.get('wm_preset', 'custom'),
            'wm_x': request.form.get('wm_x', '0.72'),
            'wm_y': request.form.get('wm_y', '0.84'),
            'wm_w': request.form.get('wm_w', '0.25'),
            'wm_h': request.form.get('wm_h', '0.13'),
        }
    except ValueError:
        return jsonify({'error': 'Invalid watermark box or radius values'}), 400

    job_id = str(uuid.uuid4())
    d = Path(tempfile.mkdtemp(prefix=f'quickconvert_{job_id}_'))
    try:
        images = collect_input_images(uploaded_files, d)
        if not images:
            raise ValueError('No supported images found in upload.')

        set_job_progress(
            job_id,
            status='processing',
            phase='queued',
            total=len(images),
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message='Upload completed',
            dir=str(d),
            zip=None,
            download_name='watermark_removed_images.zip',
            created_at=time.time()
        )
        thread = threading.Thread(
            target=process_remove_watermark_image_job,
            args=(job_id, images, d, form_params, radius),
            daemon=True
        )
        thread.start()
        return jsonify({
            'jobId': job_id,
            'downloadName': f'{images[0][1]}.jpg' if len(images) == 1 else 'watermark_removed_images.zip'
        })
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        with JOBS_LOCK:
            JOBS.pop(job_id, None)
        return jsonify({'error': str(e)}), 400


def probe_video_size(video_path):
    ffprobe = shutil.which('ffprobe')
    if not ffprobe:
        return None, None
    try:
        res = subprocess.run(
            [
                ffprobe, '-v', 'error',
                '-select_streams', 'v:0',
                '-show_entries', 'stream=width,height',
                '-of', 'csv=p=0:s=x',
                str(video_path)
            ],
            check=True,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True
        )
        line = res.stdout.strip().splitlines()[0]
        w_str, h_str = line.split('x', 1)
        return int(w_str), int(h_str)
    except Exception:
        return None, None


def process_remove_watermark_video_job(job_id, src_video, d, form_params):
    try:
        ffmpeg = shutil.which('ffmpeg')
        if not ffmpeg:
            raise RuntimeError('FFmpeg not found. Install locally with: brew install ffmpeg (Render/Docker includes it automatically).')

        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=1,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=20,
            message='Reading video dimensions...'
        )

        vw, vh = probe_video_size(src_video)
        if not vw or not vh:
            raise RuntimeError('Could not read video dimensions. Ensure the file is a valid video.')

        x, y, w, h = resolve_watermark_box(form_params, vw, vh)
        # FFmpeg delogo requires a 1px border inside the video frame
        x = max(1, min(vw - 3, x))
        y = max(1, min(vh - 3, y))
        w = max(2, min(vw - x - 1, w))
        h = max(2, min(vh - y - 1, h))

        out_path = d / f'{secure_filename(src_video.stem) or "video"}_nowm.mp4'
        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=1,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=45,
            message='Removing watermark from video with FFmpeg...'
        )

        cmd = [
            ffmpeg, '-y', '-i', str(src_video),
            '-vf', f'delogo=x={x}:y={y}:w={w}:h={h}',
            '-c:a', 'copy',
            '-movflags', '+faststart',
            str(out_path)
        ]
        res = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        if res.returncode != 0 or not out_path.exists():
            err_tail = (res.stderr or '')[-300:].strip()
            raise RuntimeError(f'FFmpeg failed: {err_tail or "Unknown error"}')

        set_job_progress(
            job_id,
            status='completed',
            phase='completed',
            total=1,
            processed=1,
            downloaded=1,
            failed=0,
            missing=0,
            percent=100,
            message='Completed',
            zip=str(out_path),
            download_name=out_path.name
        )
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        set_job_progress(job_id, status='failed', phase='failed', message=str(e), percent=0)


@app.route('/tool/remove-watermark-video/start', methods=['POST'])
def remove_watermark_video_start():
    uploaded_files = request.files.getlist('files')
    if not uploaded_files or not uploaded_files[0].filename:
        return jsonify({'error': 'Upload a video file (MP4, MOV, AVI, MKV, WEBM)'}), 400

    orig_name = Path(uploaded_files[0].filename).name
    ext = Path(orig_name).suffix.lower()
    if ext not in VIDEO_EXTENSIONS:
        return jsonify({'error': 'Unsupported video format. Use MP4, MOV, AVI, MKV or WEBM.'}), 400

    form_params = {
        'wm_preset': request.form.get('wm_preset', 'custom'),
        'wm_x': request.form.get('wm_x', '0.72'),
        'wm_y': request.form.get('wm_y', '0.84'),
        'wm_w': request.form.get('wm_w', '0.25'),
        'wm_h': request.form.get('wm_h', '0.13'),
    }

    job_id = str(uuid.uuid4())
    d = Path(tempfile.mkdtemp(prefix=f'quickconvert_{job_id}_'))
    try:
        src_path = d / (secure_filename(orig_name) or f'input{ext}')
        uploaded_files[0].save(src_path)
        out_name = f'{src_path.stem}_nowm.mp4'

        set_job_progress(
            job_id,
            status='processing',
            phase='queued',
            total=1,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message='Upload completed',
            dir=str(d),
            zip=None,
            download_name=out_name,
            created_at=time.time()
        )
        thread = threading.Thread(
            target=process_remove_watermark_video_job,
            args=(job_id, src_path, d, form_params),
            daemon=True
        )
        thread.start()
        return jsonify({'jobId': job_id, 'downloadName': out_name})
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        with JOBS_LOCK:
            JOBS.pop(job_id, None)
        return jsonify({'error': str(e)}), 400


def process_resize_image_job(job_id, images, d, target_w, target_h, out_format, keep_aspect, max_kb):
    try:
        total = len(images)
        if total == 0:
            raise ValueError('No valid image files found.')

        outdir = d / 'resized_images'
        outdir.mkdir(parents=True, exist_ok=True)
        ext_map = {'JPEG': '.jpg', 'PNG': '.png', 'WEBP': '.webp'}
        out_ext = ext_map.get(out_format, '.jpg')

        set_job_progress(
            job_id,
            status='processing',
            phase='images',
            total=total,
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message=f'Resizing images... 0 / {total}'
        )

        processed_count = 0
        ok_count = 0
        failed_count = 0
        summary_lines = [f'Format: {out_format}', f'Keep aspect: {keep_aspect}', '']
        output_files = []

        for src_path, out_stem in images:
            try:
                with Image.open(src_path) as raw_im:
                    im = prepare_rgb_image(raw_im) if out_format == 'JPEG' else ImageOps.exif_transpose(raw_im)
                    if target_w and target_h:
                        if keep_aspect:
                            im.thumbnail((target_w, target_h), Image.Resampling.LANCZOS)
                        else:
                            im = im.resize((target_w, target_h), Image.Resampling.LANCZOS)
                    elif target_w:
                        new_h = max(1, int(round(im.height * (target_w / im.width))))
                        im = im.resize((target_w, new_h), Image.Resampling.LANCZOS)
                    elif target_h:
                        new_w = max(1, int(round(im.width * (target_h / im.height))))
                        im = im.resize((new_w, target_h), Image.Resampling.LANCZOS)

                    out_path = outdir / f'{out_stem}{out_ext}'
                    if out_format == 'JPEG':
                        size_bytes, w, h, q = compress_pil_to_max_kb(im, max_kb, out_path, default_quality=88)
                        summary_lines.append(f'{out_path.name} | {w}x{h} | {round(size_bytes / 1024, 1)} KB | q={q}')
                    elif out_format == 'WEBP':
                        im.save(out_path, format='WEBP', quality=85, method=4)
                        summary_lines.append(f'{out_path.name} | {im.width}x{im.height} | {round(out_path.stat().st_size / 1024, 1)} KB')
                    else:
                        im.save(out_path, format='PNG', optimize=True)
                        summary_lines.append(f'{out_path.name} | {im.width}x{im.height} | {round(out_path.stat().st_size / 1024, 1)} KB')
                    output_files.append(out_path)
                    ok_count += 1
            except Exception as e:
                failed_count += 1
                summary_lines.append(f'{out_stem} | FAILED | {e}')

            processed_count += 1
            percent = round((processed_count / total) * 100) if total else 100
            set_job_progress(
                job_id,
                status='processing',
                phase='images',
                total=total,
                processed=processed_count,
                downloaded=ok_count,
                failed=failed_count,
                missing=0,
                percent=percent,
                message=f'Resizing images... {processed_count} / {total}'
            )

        if not output_files:
            raise ValueError('Could not resize any image.')

        if len(output_files) == 1:
            single_out = output_files[0]
            set_job_progress(
                job_id,
                status='completed',
                phase='completed',
                total=total,
                processed=processed_count,
                downloaded=ok_count,
                failed=failed_count,
                missing=0,
                percent=100,
                message='Completed',
                zip=str(single_out),
                download_name=single_out.name
            )
            return

        summary_file = d / 'resize_summary.txt'
        summary_file.write_text('\n'.join(summary_lines), encoding='utf-8')
        z = d / 'resized_images.zip'
        with zipfile.ZipFile(z, 'w', zipfile.ZIP_STORED) as zz:
            for p in output_files:
                zz.write(p, arcname=p.name)
            zz.write(summary_file, arcname='resize_summary.txt')

        set_job_progress(
            job_id,
            status='completed',
            phase='completed',
            total=total,
            processed=total,
            downloaded=ok_count,
            failed=failed_count,
            missing=0,
            percent=100,
            message='Completed',
            zip=str(z),
            download_name='resized_images.zip'
        )
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        set_job_progress(job_id, status='failed', phase='failed', message=str(e), percent=0)


@app.route('/tool/resize-image/start', methods=['POST'])
def resize_image_start():
    uploaded_files = request.files.getlist('files')
    if not uploaded_files or not any(f.filename for f in uploaded_files):
        return jsonify({'error': 'Upload image(s), folder, or ZIP file'}), 400

    try:
        raw_w = (request.form.get('width') or '').strip()
        raw_h = (request.form.get('height') or '').strip()
        target_w = max(16, min(8000, int(raw_w))) if raw_w else None
        target_h = max(16, min(8000, int(raw_h))) if raw_h else None
        out_format = (request.form.get('format') or 'JPEG').strip().upper()
        if out_format not in ('JPEG', 'PNG', 'WEBP'):
            out_format = 'JPEG'
        keep_aspect = request.form.get('keep_aspect') == '1'
        raw_max_kb = (request.form.get('max_kb') or '').strip()
        max_kb = float(raw_max_kb) if raw_max_kb else None
    except ValueError:
        return jsonify({'error': 'Invalid resize dimensions or KB value'}), 400

    job_id = str(uuid.uuid4())
    d = Path(tempfile.mkdtemp(prefix=f'quickconvert_{job_id}_'))
    try:
        images = collect_input_images(uploaded_files, d)
        if not images:
            raise ValueError('No supported images found in upload.')

        ext_map = {'JPEG': '.jpg', 'PNG': '.png', 'WEBP': '.webp'}
        single_name = f'{images[0][1]}{ext_map[out_format]}'
        set_job_progress(
            job_id,
            status='processing',
            phase='queued',
            total=len(images),
            processed=0,
            downloaded=0,
            failed=0,
            missing=0,
            percent=0,
            message='Upload completed',
            dir=str(d),
            zip=None,
            download_name=single_name if len(images) == 1 else 'resized_images.zip',
            created_at=time.time()
        )
        thread = threading.Thread(
            target=process_resize_image_job,
            args=(job_id, images, d, target_w, target_h, out_format, keep_aspect, max_kb),
            daemon=True
        )
        thread.start()
        return jsonify({
            'jobId': job_id,
            'downloadName': single_name if len(images) == 1 else 'resized_images.zip'
        })
    except Exception as e:
        shutil.rmtree(d, ignore_errors=True)
        with JOBS_LOCK:
            JOBS.pop(job_id, None)
        return jsonify({'error': str(e)}), 400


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

    if slug in ('url-images', 'face', 'compress-image', 'remove-watermark-image', 'remove-watermark-video', 'resize-image'):
        raise ValueError('Use the progress endpoint from this page.')

    raise ValueError('Tool not implemented')

if __name__=='__main__':
    app.run(host='0.0.0.0', port=int(os.environ.get('PORT','5000')), debug=True)
