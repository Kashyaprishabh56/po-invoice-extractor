# Deployment Guide

This application can be deployed to several free cloud platforms. Choose one:

## Option 1: Railway (Recommended - Easiest)

**Free tier:** $5/month credit (~500 hours)

### Steps:
1. Go to [railway.app](https://railway.app) → Sign up with GitHub
2. Click **"New Project"** → **"Deploy from GitHub repo"**
3. Select your `po-invoice-extractor` repository
4. Railway auto-detects `Dockerfile` and `railway.toml`
5. Click **Deploy**
5. Get your URL: `https://your-app.up.railway.app`

### Environment Variables (if needed):
- No required env vars for basic deployment
- Optional: `PORT=8000` (auto-set by Railway)

---

## Option 2: Render (Free Tier Available)

**Free tier:** 750 hours/month, spins down after 15 min inactivity

### Steps:
1. Go to [render.com](https://render.com) → Sign up with GitHub
2. Click **"New"** → **"Web Service"**
3. Connect your GitHub repo
4. Render detects `render.yaml` automatically
5. Click **Create Web Service**
6. Get your URL: `https://your-app.onrender.com`

### Notes:
- First deploy takes ~5-10 minutes
- Free tier spins down after 15 min idle (cold start ~30s)

---

## Option 3: Fly.io (Free Tier Available)

**Free tier:** 3 shared-cpu-1x VMs, 160GB monthly transfer

### Steps:
1. Install Fly CLI: `curl -L https://fly.io/install.sh | sh`
2. Login: `fly auth login`
3. Launch: `fly launch` (in project folder, detects `fly.toml`)
3. Deploy: `fly deploy`
4. Get your URL: `https://your-app.fly.dev`

---

## Option 4: Docker + Any VPS

### Build locally:
```bash
docker build -t po-invoice-extractor .
docker run -p 8000:8000 po-invoice-extractor
```

### Deploy to VPS (DigitalOcean, Linode, Hetzner, etc.):
```bash
# On server
docker pull yourusername/po-invoice-extractor
docker run -d -p 80:8000 --restart unless-stopped yourusername/po-invoice-extractor
```

---

## Quick Start: Railway (5 minutes)

```bash
# 1. Push to GitHub (if not done)
cd "E:\User\IT\data exctraction"
git remote add origin https://github.com/YOUR_USERNAME/po-invoice-extractor.git
git push -u origin main

# 2. Go to railway.app → New Project → Deploy from GitHub
# 3. Select repo → Deploy
# 4. Copy your URL
```

---

## Production Checklist

- [ ] Update `.gitignore` to exclude sensitive data
- [ ] Set up custom domain (optional)
- [ ] Configure HTTPS (automatic on Railway/Render/Fly)
- [ ] Set up monitoring/alerts
- [ ] Configure backup strategy for uploaded files
- [ ] Set resource limits (memory/CPU)

---

## Troubleshooting

| Issue | Solution |
|-------|----------|
| Build fails | Check Dockerfile, ensure all deps in requirements.txt |
| App crashes | Check logs: `railway logs` / `fly logs` / Render dashboard |
| Health check fails | Ensure `/api/health` returns 200 |
| PDF parsing fails | Ensure poppler-utils installed (in Dockerfile) |
| File upload fails | Check upload directory permissions |

---

## Local Development

```bash
# With Docker
docker-compose up --build

# Without Docker
cd backend
pip install -r requirements.txt
uvicorn main:app --reload --port 8000
```

Then open: `http://localhost:8000`