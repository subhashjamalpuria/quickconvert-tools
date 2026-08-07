# QuickConvert Tools

Flask based PDF/file conversion toolkit with CSV/Excel image URL downloader.

## Main features

- Compress PDF
- Merge PDF
- Split PDF
- Rotate PDF
- Delete / extract / organize PDF pages
- Number pages
- Watermark / crop / flatten PDF
- Protect / unlock PDF
- PDF to JPG ZIP
- JPG/PNG to PDF
- PDF to Word
- Word to PDF
- PDF to Excel
- Excel to PDF
- PPT to PDF
- PDF to PPT
- TXT / HTML / CSV to PDF
- CSV to Excel
- Excel to CSV
- Images to DOCX
- CSV/Excel image URL downloader with real image-processing progress

### Image URL naming rules

For the URL image downloader:

1. If `Personal Photo` exists and `SRN` / `srn` exists, image name uses SRN.
2. If SRN is blank/missing and `username` exists, image name uses username.
3. If the sheet has exactly two columns and one contains the image URL, the other column is used as the file name.
4. If there is only a URL, the original file name from the URL is used.
5. Output is returned as `images.zip`.
6. ZIP can also contain `missing_images.txt`, `failed_urls.txt`, and `download_summary.txt`.

## Privacy / temporary files

Uploads and converted files are created only in the operating system temporary directory. Normal conversions are read into memory before the temporary job directory is deleted. URL-image jobs are deleted after the ZIP is downloaded.

No project `work/` folder is required.

---

# Run locally on macOS

## 1. Open terminal in the project

```bash
cd /path/to/quickconvert-tools
```

## 2. Create virtual environment

```bash
python3 -m venv .venv
source .venv/bin/activate
```

## 3. Install Python packages

```bash
pip install --upgrade pip
pip install -r requirements.txt
```

## 4. Install LibreOffice

LibreOffice is required for Word/Excel/PPT -> PDF conversions.

```bash
brew install --cask libreoffice
```

## 5. Run

```bash
python3 app.py
```

Open:

```text
http://127.0.0.1:5000
```

---

# Push to GitHub

Create a new empty GitHub repository, for example `quickconvert-tools`.

Then from this project folder run:

```bash
git init
git add .
git commit -m "Initial QuickConvert deploy"
git branch -M main
git remote add origin https://github.com/YOUR_USERNAME/quickconvert-tools.git
git push -u origin main
```

Replace `YOUR_USERNAME` with your GitHub username.

If the repo already has a remote, check it with:

```bash
git remote -v
```

---

# Deploy FREE on Render

This repository includes both a `Dockerfile` and `render.yaml`.

Docker is recommended because this app needs LibreOffice for Word/Excel/PPT conversions.

## Option A - Render Blueprint (easiest)

1. Push this repository to GitHub.
2. Sign in to Render.
3. Click **New -> Blueprint**.
4. Connect your GitHub repository.
5. Render detects `render.yaml`.
6. Confirm the service.
7. Make sure the instance type is **Free**.
8. Deploy.

After deployment you will get a URL similar to:

```text
https://quickconvert-tools.onrender.com
```

The URL-image tool will then be:

```text
https://quickconvert-tools.onrender.com/tool/url-images
```

## Option B - Create Web Service manually

1. Render Dashboard -> **New -> Web Service**.
2. Connect your GitHub repository.
3. Set **Language / Runtime = Docker**.
4. Dockerfile path: `./Dockerfile`.
5. Instance type: **Free**.
6. Health Check Path: `/health`.
7. Deploy.

No custom build command or start command is needed in Docker mode because the Dockerfile already contains the start command.

---

# Important Render settings

The Docker container starts Gunicorn with:

```text
gunicorn app:app --bind 0.0.0.0:$PORT --workers 1 --threads 8 --timeout 600
```

Keep **workers = 1** for the current URL-image progress implementation because job progress is stored in the Python process memory (`JOBS`). Multiple Gunicorn workers could cause a progress request to reach a different worker.

`threads = 8` still allows concurrent HTTP requests such as progress polling while a background image job is running.

---

# Render Free plan limitations

Render Free web services are intended for hobby/testing use, not production.

Important limitations:

- A Free web service spins down after 15 minutes without inbound traffic.
- The next request wakes it up and can take around a minute.
- The filesystem is ephemeral, which is fine for this app because files are temporary.
- Free services have monthly usage/bandwidth limits.
- Large PDF/LibreOffice conversions can be constrained by free-instance CPU/RAM.
- A very high volume of outbound image downloads can also hit Render's free-service limits.

If you later need heavy public usage, move to a paid instance or a dedicated VPS.

---

# Project structure

```text
quickconvert-tools/
├── app.py
├── requirements.txt
├── Dockerfile
├── render.yaml
├── README.md
├── .gitignore
├── .dockerignore
├── static/
│   └── style.css
└── templates/
    ├── index.html
    └── tool.html
```

---

# Troubleshooting

## `Import "fitz" could not be resolved`

Install packages inside the selected virtual environment:

```bash
source .venv/bin/activate
pip install -r requirements.txt
```

In VS Code choose:

```text
Command Palette -> Python: Select Interpreter -> .venv/bin/python
```

`fitz` comes from the `PyMuPDF` package. Do not install the unrelated `fitz` package.

## LibreOffice not found locally

macOS:

```bash
brew install --cask libreoffice
```

On Render, the Dockerfile installs LibreOffice automatically.

## Render deploy works but progress says job not found

Confirm the service is using the Dockerfile's Gunicorn command with exactly one worker.

## Old local `work/` directory exists

It is from an older version and can be removed:

```bash
rm -rf work
```

The current version uses system temporary directories instead.

cd /Users/capturingmoments/Downloads/quickconvert_render_ready

python3 -m venv .venv

source .venv/bin/activate

python3 -m pip install --upgrade pip

python3 -m pip install -r requirements.txt

python3 app.py
