# NITDA BYOD registration

Google Form -> Apps Script -> Flask (app.py) -> Supabase -> email (Brevo).

## 1. Supabase
1. Create a project, open SQL Editor and run `schema.sql`.
2. Add approvers: `insert into byod_supervisors values ('boss@example.com','Boss Name');` (lowercase).
3. In project settings, copy the project URL and the **secret** (service_role) key. Never commit it.

## 2. Email (Brevo)
1. Create an account and verify your sender address (an organisation domain delivers better than Gmail).
2. Create an API key. If Brevo blocks unknown IP addresses, allow your host or turn that restriction off.

## 3. Run locally
    python -m venv .venv
    .venv\Scripts\activate          # Mac/Linux: source .venv/bin/activate
    pip install -r requirements.txt pytest
    copy .env.example .env          # Mac/Linux: cp
    pytest
    flask --app app run
Fill in `.env` first. Open http://localhost:5000 and expect `ok`.

## 4. Deploy (Render web service)
- Build: `pip install -r requirements.txt`
- Start: `gunicorn app:app --timeout 90`
- Add every `.env.example` value under Environment. Set `BASE_URL` to the Render URL.
- `WEBHOOK_SECRET` and `ADMIN_PASSWORD`: long random strings (`python -c "import secrets;print(secrets.token_urlsafe(32))"`).

## 5. Google Form
Question titles must be exactly: Full Name, Email Address, Phone Number, Department, Device Type,
Device Make/Model, Operating System, MAC Address, Serial Number, Supervisor Name, Supervisor Email.
1. In the response Sheet: Extensions > Apps Script, paste `apps_script.gs`.
2. Project Settings > Script properties: `APP_URL` (no trailing slash), `WEBHOOK_SECRET`.
3. Triggers > Add: `onFormSubmit`, source "From spreadsheet", event "On form submit". Authorise.

## Running it
- IT inspection list: `/admin` (admin password).
- Inspection time: set `INSPECTION_WINDOW` to change the default 11 AM to 2 PM wording.
- Daily IT summary: add a daily time trigger for `dailyDigest` in Apps Script.
- Excel report: `/admin/export` (any username, admin password).
- Resend email or renew an expired link: `/admin/resend/BYOD-000001`.
- Revoke a pass: set `status` to `revoked` in Supabase.

## Limits
- Free Render sleeps when idle (first click is slow); free Supabase pauses after a quiet week.
- Anyone holding an emailed link can use it, so recipients must not forward them.
- The gate guard must check that the scanned page is on your own domain and match the serial number.
