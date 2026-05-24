# PPD Purple Drone — MIS Processor

A web app that processes your daily MIS file and generates a formatted Excel performance report.

## Deploy on Render (Free — Recommended)

1. Create a free account at https://render.com
2. Click **New → Web Service**
3. Connect your GitHub account and upload this folder as a repo, OR use **Deploy from existing repo**
4. Set these settings:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app --timeout 300 --workers 2`
   - **Instance Type:** Free
5. Click **Deploy** — your app will be live at `https://your-app.onrender.com`

## Deploy on Railway (Alternative)

1. Create account at https://railway.app
2. New Project → Deploy from GitHub repo
3. Railway auto-detects Python and uses the Procfile
4. Your app goes live at `https://your-app.railway.app`

## Run Locally

```bash
pip install -r requirements.txt
python app.py
```
Open http://localhost:5000

## How it works

- Upload your daily MIS `.xlsb` or `.xlsx` file
- Select filters (Round, SDD/NDD, Mode of Transport, Channel)
- Click Generate — server processes the file and returns formatted Excel
- Excel has: purple headers, DC row colours, borders, active filters, freeze panes

## File format expected

Sheet named **RAW DATA** with these columns:
- Column C: Channel
- Column M: DC
- Column N: OFD-Date
- Column S: Sdd/Ndd
- Column W: Status
- Column AH: Round
- Column AJ: S2D/Performance (0/1/2/3 = delivery day, else Pending)
