# iMatiz Technology – Performance Evaluation Test

## Run on your PC
```
pip install -r requirements.txt
python app.py
```
Open http://127.0.0.1:5000. Put the Gmail App Password in `app.py` (GMAIL SETTINGS section)
or set the environment variable `GMAIL_APP_PASSWORD`.

## Upload to GitHub
Upload these files: `app.py`, `questions.xlsx`, `requirements.txt`, `render.yaml`, `.gitignore`, `README.md`.
Results files are ignored by `.gitignore` (they hold employee data).
**Do not paste the Gmail password into `app.py` if the repo is public.**

## Deploy on Render
1. Render → **New → Blueprint** → pick this GitHub repo. Render reads `render.yaml`.
2. Render asks for **GMAIL_APP_PASSWORD** → paste the 16-letter Gmail App Password.
3. Click **Apply**. The site opens at `https://<name>.onrender.com`.

To change the password later: Render → service → **Environment** → edit `GMAIL_APP_PASSWORD` → Save.

### Notes
- **Mails need a paid instance.** Render's Free plan blocks Gmail's mail ports (465/587),
  so `render.yaml` uses the `starter` plan. On Free, the test works but mails fail.
- Results are saved on a 1 GB Persistent Disk (`/var/data`). Without a disk, results and
  running tests are lost every restart/redeploy. (The admin still gets the Excel by mail.)
- Keep 1 gunicorn worker – OTPs are held in memory.
- To change questions: replace `questions.xlsx` in GitHub; Render redeploys automatically.
