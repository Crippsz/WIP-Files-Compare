# Daily WIP Compare Web App

A powerful, production-ready web application for comparing MMS and PRMS Excel files.

## Features

✨ **Easy Upload** — Drag and drop or select multiple Excel files
🔄 **Automatic Matching** — Matches MMS to PRMS by Ticket and Lot numbers
📊 **Comprehensive Report** — 6 detailed output sheets with analysis
⚡ **Fast Processing** — Handles multiple large files efficiently
🎨 **Modern UI** — Clean, responsive web interface

## Local Development

### Quick Start

1. **Install dependencies:**
   ```bash
   python -m pip install -r requirements.txt
   ```

2. **Run the app:**
   ```bash
   python web_app.py
   ```

3. **Open in browser:**
   ```
   http://localhost:8080
   ```

## Production Deployment

### Option 1: Deploy to Render (Recommended)

Render is the easiest public host for this Flask app.

1. Push your repo to GitHub.
2. Create a public or private repository.
3. Connect the repo to Render.
4. Render will detect `render.yaml` and use it to create the service.
5. Set the environment variable `FLASK_SECRET_KEY` in Render.

Your app will be available publicly with a Render URL.

### Option 2: Deploy to Heroku (Recommended for beginners)

1. Install Heroku CLI
2. Create a Procfile:
   ```
   web: gunicorn web_app:app
   ```
3. Deploy:
   ```bash
   heroku create
   heroku config:set FLASK_SECRET_KEY=$(python -c 'import secrets; print(secrets.token_hex(32))')
   git push heroku main
   ```

### Option 2: Deploy to PythonAnywhere

1. Sign up at https://www.pythonanywhere.com
2. Upload your code
3. Configure a new web app pointing to `web_app.py`
4. Set environment variable `FLASK_SECRET_KEY`

### Option 3: Deploy to a Linux Server (VPS/Linode/AWS)

1. **Install dependencies:**
   ```bash
   pip install -r requirements-prod.txt
   ```

2. **Run with Gunicorn:**
   ```bash
   gunicorn -w 4 -b 0.0.0.0:8080 web_app:app
   ```

3. **(Optional) Use Nginx as reverse proxy:**
   ```nginx
   server {
       listen 80;
       server_name your-domain.com;
       location / {
           proxy_pass http://127.0.0.1:8080;
       }
   }
   ```

### Option 4: Docker Deployment

Create a `Dockerfile`:

```dockerfile
FROM python:3.10-slim
WORKDIR /app
COPY requirements-prod.txt .
RUN pip install -r requirements-prod.txt
COPY . .
ENV FLASK_SECRET_KEY=your-secret-key-here
CMD ["gunicorn", "-w", "4", "-b", "0.0.0.0:8080", "web_app:app"]
```

Build and run:
```bash
docker build -t wip-compare .
docker run -p 8080:8080 wip-compare
```

## Environment Variables

Set these in production:

- `FLASK_SECRET_KEY` — Secret key for session management (generate with `python -c 'import secrets; print(secrets.token_hex(32))'`)
- `FLASK_ENV` — Set to `production` in production
- `FLASK_DEBUG` — Set to `0` in production

## Output Files

The app generates a workbook with 6 sheets:

1. **MMS Files** — All detected MMS records
2. **PRMS File** — All detected PRMS records
3. **MMS vs PRMS** — Matched records with comparison data
4. **Summary** — Statistics and build time
5. **Unmatched MMS WIPS** — MMS records with no PRMS match
6. **Unmatched PRMS** — PRMS records with no MMS match (optional filter)

## CLI Alternative

You can also run this as a command-line app:

```bash
python daily_wip_compare_app.py -i path/to/files -o output.xlsx
```

Or with a desktop GUI:

```bash
python daily_wip_compare_app.py --gui
```

## Troubleshooting

**"File format is not valid"**
- Ensure your source files are valid `.xlsx` files
- Try re-saving them in Excel

**"No files were found"**
- Check that your MMS files have both "Product Description" and "Ticket Number" headers
- Check that your PRMS file has a sheet named "WIP Bin MovementDetails 11" (or specify a custom name)

**"Permission error"**
- On Windows, ensure no other programs have the Excel files open
- Check that the temp folder has write permissions

## Support

For issues or questions, check the code or review the logic in `daily_wip_compare_app.py`.
