import os, re
from datetime import datetime
os.environ.update(WEBHOOK_SECRET="s", IT_EMAIL="it@x.ng", ADMIN_PASSWORD="p")
import app as m

DB = {"byod_requests": [], "byod_supervisors": [{"email": "boss@x.ng"}]}
class Q:
    def __init__(s, t): s.rows, s.f, s.op, s.d = DB[t], [], None, None
    def select(s, *a): return s
    def limit(s, *a): return s
    def order(s, *a): return s
    def range(s, *a): return s
    def eq(s, k, v): s.f.append((k, v)); return s
    def insert(s, d): s.op, s.d = "i", d; return s
    def update(s, d): s.op, s.d = "u", d; return s
    def execute(s):
        if s.op == "i":
            n = len(s.rows) + 1
            s.rows.append({"id": n, "request_id": f"BYOD-{n:06}", "notified": False, "token_hash": None, "token_expires": None, **s.d})
            hit = [s.rows[-1]]
        else:
            hit = [r for r in s.rows if all(r.get(k) == v for k, v in s.f)]
            if s.op == "u":
                for r in hit: r.update(s.d)
        return type("R", (), {"data": [dict(r) for r in hit]})

mail = []
m.table = lambda name="byod_requests": Q(name)
m.send = lambda to, subject, html, attachment=None: mail.append((to, html, attachment))
c = m.app.test_client()
link = lambda kind: re.findall(rf"/{kind}/([\w-]+)", "".join(x[1] for x in mail))[-1]

def test_flow():
    form = {k: "a" for k in m.FIELDS} | {"Email Address": "me@x.ng", "Supervisor Email": "boss@x.ng"}
    body = {"submission_key": "k1", "fields": form}
    assert c.post("/webhook/registration", json=body).status_code == 401
    post = lambda b: c.post("/webhook/registration", json=b, headers={"X-Webhook-Secret": "s"})
    assert post(body).json["status"] == "pending"
    assert post(body).json["duplicate"] and len(DB["byod_requests"]) == 1
    t = link("decide")
    assert c.get(f"/decide/{t}").status_code == 200
    assert c.post(f"/decide/{t}", data={"choice": "approved"}).status_code == 200
    assert c.post(f"/decide/{t}", data={"choice": "approved"}).status_code == 410
    assert "11:00 AM" in mail[-1][1] and not any(x[0] == "it@x.ng" for x in mail)
    auth = ("a", "p")
    DB["byod_requests"][0]["inspection_date"] = "2020-01-01"
    assert "BYOD-000001" in c.get("/admin", auth=auth).text
    assert c.post("/webhook/digest", headers={"X-Webhook-Secret": "s"}).json["due"] == 1
    url = "/admin/inspect/BYOD-000001"
    assert c.post(url, auth=auth, data={"choice": "compliant"}).status_code == 400
    assert c.post(url, auth=auth, data={"choice": "compliant", "csrf": m.csrf()}).status_code == 200
    assert mail[-1][2].startswith(b"\x89PNG")
    bad = {"submission_key": "k2", "fields": form | {"Supervisor Email": "me@x.ng"}}
    assert post(bad).json["status"] == "rejected"
    assert c.get("/verify/nonsense").status_code == 404
    assert c.get("/admin/export").status_code == 401
    assert c.get("/admin/export", auth=("a", "p")).status_code == 200

def test_friday_evening():
    assert m.inspection_date(datetime(2026, 11, 6, 17, tzinfo=m.LAGOS)).isoformat() == "2026-11-11"
