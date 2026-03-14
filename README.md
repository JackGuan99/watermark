# PPTX Watermark Tool (v2.1)

This app adds or removes image assets in PPTX slides.

## Version
- Current version: `2.1`
- Previous versions: `2.0`, `1.1`, `1.0`

## What's new in 2.1
- Position picker preloads several PPT pages (default 6) for easier coordinate selection.
- Added macOS packaging support (`.app` + optional `.dmg`).
- Added GitHub Actions workflow to build macOS artifacts automatically.
- Added a Flask-based web UI (`web_app.py`) for browser use.

## Project files
- CLI/core: `watermark_ppt.py`
- Desktop UI: `ppt_watermark_gui.py`
- Web UI (Flask): `web_app.py`
- Web templates: `templates/index.html`
- Web static assets: `static/`
- Windows build: `build_exe.ps1`
- macOS build: `build_mac.sh`, `build_mac.command`
- GitHub Actions mac build: `.github/workflows/build-macos.yml`
- Changelog: `CHANGELOG.md`
- Version file: `VERSION`

## 1) Prepare conda env

```bash
conda create -n ppt_mask_env python=3.11 -y
conda run -n ppt_mask_env pip install -r requirements.txt
```

## 2) CLI usage

Add action:

```bash
conda run -n ppt_mask_env python watermark_ppt.py --action add -i input.pptx -w image.png -o output_add.pptx --mode watermark --position bottom-right
```

Remove action by position:

```bash
conda run -n ppt_mask_env python watermark_ppt.py --action remove -i input.pptx -o output_removed.pptx --position custom --x 2 --y 3 --unit cm
```

## 3) Run desktop UI

```bash
conda run -n ppt_mask_env python ppt_watermark_gui.py
```

In desktop UI:
- Choose `Action` = `add` or `remove`.
- Click `Pick on slide` to open position picker with preloaded slide previews.
- Click any preview page and set coordinates on the large preview canvas.

## 4) Run web UI

```bash
conda run -n ppt_mask_env python web_app.py
```

Then open:
- `http://127.0.0.1:5000`

In web UI:
- Upload input `.pptx`.
- For `add`, also upload image file.
- Set action/mode/position/unit and optional size/opacity/tolerance params.
- Submit and the output PPTX will download automatically.

Current web limitation:
- Desktop slide preview picker is not included yet; for precise placement use `position=custom` with manual `x/y`.

## 5) Deploy to Render and bind GoDaddy domain

This repository is now ready for Render deployment:
- `render.yaml` (Blueprint)
- `Procfile`
- `gunicorn` in `requirements.txt`

### 5.1 Deploy web service on Render

1. Push project to GitHub.
2. In Render, create a new Web Service (Python) from that repo.
3. Build command: `pip install -r requirements.txt`
4. Start command: `gunicorn web_app:app`
5. Add env var as needed:
   - `MAX_UPLOAD_MB=150`
   - `FLASK_SECRET_KEY` (any long random string)

After deployment, verify your Render URL works first, for example:
- `https://<your-service>.onrender.com`

### 5.2 Bind your GoDaddy domain (`tujieguan.com`)

1. In Render service settings, add custom domains:
   - `tujieguan.com`
   - `www.tujieguan.com`
2. Render will show required DNS records.
3. Open GoDaddy DNS management and create records exactly as Render requires:
   - host `@` for root domain
   - host `www` for subdomain
4. Remove conflicting old records for `@` or `www` if present.
5. Wait for DNS propagation, then click Verify in Render.

Tips:
- Keep both apex (`tujieguan.com`) and `www` bound.
- Render will provision HTTPS certificate automatically after DNS is correct.

## 6) Build Windows EXE

```bash
powershell -ExecutionPolicy Bypass -File .\build_exe.ps1
```

Output:
- `dist\PPTWatermarkApp_v2.1.exe`

## 7) Build macOS app

Important:
- macOS binaries must be built on macOS (cannot be cross-compiled from Windows with PyInstaller).

### 7.1 Build directly on a Mac

```bash
chmod +x build_mac.sh
bash ./build_mac.sh
```

Output:
- `dist/PPTWatermarkApp_v2.1_mac.app`
- `dist/PPTWatermarkApp_v2.1_mac.dmg` (if `hdiutil` is available)

Optional parameters:

```bash
bash ./build_mac.sh <conda_env_name> <app_name>
```

If you do not use conda on Mac:

```bash
USE_CONDA=0 bash ./build_mac.sh "" "PPTWatermarkApp_v2.1_mac"
```

### 7.2 Build macOS app with GitHub Actions

- Push code to GitHub.
- Run workflow: `Build macOS App`.
- Download artifacts:
  - `PPTWatermarkApp_v2.1_mac-app`
  - `PPTWatermarkApp_v2.1_mac-dmg`

## Notes
- Only `.pptx` is supported (not `.ppt`).
- Remove action deletes at most one matching picture per slide.
- Max upload size for web UI defaults to `150 MB` (set env `MAX_UPLOAD_MB` to adjust).
