# Finance App

This is a small Flask finance app that tracks client dues and can export Excel/PDF.

## Prepare

1. Create and activate a virtualenv:

```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

2. Run locally:

```powershell
python app.py
# or (production-like) with gunicorn
gunicorn -w 4 -b 0.0.0.0:8000 app:app
```

## Deploy options

### Render (simple)
1. Create a Git repo and push your code to GitHub.
2. Create a new Web Service on Render and connect your GitHub repo.
3. Build command: `pip install -r requirements.txt`
4. Start command: `gunicorn -w 4 -b 0.0.0.0:$PORT app:app`
5. Set any environment variables required by your deployment in the Render dashboard.

### Fly.io
1. Install `flyctl` and run `fly launch` in this repo.
2. Set build/runtime to use the `requirements.txt` and a Procfile.
3. Deploy with `fly deploy`.

## Public access
If you want external users to access shared PDFs, host the app on a public URL (Render, Fly, DigitalOcean, etc.) or use a tunnel like `ngrok` for short-term sharing:

```powershell
ngrok http 5000
```

Then use the generated `https://...` URL to share your app publicly.

## Docker (recommended for many hosts)

Build and run locally with Docker:

```bash
docker build -t finance-app:latest .
docker run -p 5000:5000 finance-app:latest
```

To publish the image to Docker Hub (replace `<user>`):

```bash
docker tag finance-app:latest <user>/finance-app:latest
docker push <user>/finance-app:latest
```

Many hosts (Render, Fly.io, DigitalOcean App Platform) can deploy directly from a Docker image or Dockerfile.

## Quick public link (ngrok)

1. Install ngrok from https://ngrok.com and sign in.
2. Run your app locally:

```powershell
python app.py
# or
gunicorn -w 4 -b 0.0.0.0:5000 app:app
```

3. Start ngrok to get a public HTTPS URL:

```bash
ngrok http 5000
```

Use the generated `https://...` URL for sharing.

## Initialize repository helper

A helper PowerShell script `setup_repo.ps1` is included to initialize a local git repo and optionally create & push a GitHub repository using the GitHub CLI (`gh`).

Usage (PowerShell, run from project root):

```powershell
.\setup_repo.ps1

# If you have `gh` installed the script will prompt for a repo name and create + push the repo.
# If `gh` is not available the script prints the `git remote` and `git push` commands to run.
```

Ensure `git` is installed and available on PATH before running the script.
