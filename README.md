# iMatiz Technology – Performance Evaluation Test

Employees sign in with their **name only** (no email, no OTP, no ID).
After submitting, each employee sees **only their own result** on the screen.
No mails are sent. All results go into `performance_results.xlsx`, which the admin
downloads from **`/admin`**.

## Run on your PC
```
pip install -r requirements.txt
python app.py
```
Open http://127.0.0.1:5000 (admin page: http://127.0.0.1:5000/admin — set `ADMIN_PASSWORD` first).

## Upload to GitHub
Upload: `app.py`, `questions.xlsx`, `requirements.txt`, `render.yaml`, `.gitignore`, `README.md`.

## Deploy on Render
1. Render → **New → Blueprint** → pick this GitHub repo. Render reads `render.yaml`.
2. Render asks for **ADMIN_PASSWORD** → type a password for the admin page.
3. Click **Apply**. Site: `https://<name>.onrender.com`, admin: `https://<name>.onrender.com/admin`.

### Important (Free plan)
On the Free plan, saved files are wiped when the app restarts or sleeps
(after 15 minutes with no visitors). So:
- Run the test for everyone in one sitting, then **download the Excel from /admin right away**.
- For permanent storage, switch to the paid `starter` plan and turn on the disk in `render.yaml`.

To change questions: replace `questions.xlsx` in GitHub; Render redeploys automatically.
