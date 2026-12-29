"""Automated smoke test for the online-test-platform backend.

Runs against the real Flask app in-process (no server needed) and exercises
the flows described in TESTING_GUIDE.md that can be verified without a
browser: login/captcha, attempt lifecycle, auto-save, server-side deadline
enforcement, grace period, late-submission filtering, one-attempt lock,
and admin endpoints.

All mutable files under backend/uploads are backed up first and restored in
a finally block, so the run leaves no lasting changes behind.
"""

import importlib.util
import json
import os
import shutil
import sys
import uuid
from datetime import datetime, timedelta
from pathlib import Path

import pandas as pd

BASE = Path(__file__).resolve().parent
BACKEND = BASE / "backend"
UPLOADS = BACKEND / "uploads"

RESULTS = []

# ---------------------------------------------------------------- utilities


def check(name, condition, detail=""):
    status = "PASS" if condition else "FAIL"
    RESULTS.append((status, name, detail))
    print(f"[{status}] {name}" + (f" -> {detail}" if detail else ""))
    return condition


def load_module():
    spec = importlib.util.spec_from_file_location("bb_app", BACKEND / "app.py")
    mod = importlib.util.module_from_spec(spec)
    sys.modules["bb_app"] = mod
    spec.loader.exec_module(mod)
    return mod


def read_json(path):
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def write_json(path, data):
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=2)


# ---------------------------------------------------------------- backup


FILES_TO_BACKUP = [
    "attempts.json",
    "test_settings.json",
    "results.jsonl",
    "results.xlsx",
    "candidates.xlsx",
]


def backup():
    backup_dir = UPLOADS / ".smoke_backup"
    if backup_dir.exists():
        shutil.rmtree(backup_dir)
    backup_dir.mkdir()
    for name in FILES_TO_BACKUP:
        src = UPLOADS / name
        if src.exists():
            shutil.copy2(src, backup_dir / name)
    return backup_dir


def restore(backup_dir):
    for name in FILES_TO_BACKUP:
        src = backup_dir / name
        dst = UPLOADS / name
        if src.exists():
            shutil.copy2(src, dst)
        elif dst.exists():
            os.remove(dst)
    shutil.rmtree(backup_dir)


def add_test_candidates(ids):
    path = UPLOADS / "candidates.xlsx"
    df = pd.read_excel(path)
    phone_col = next(c for c in df.columns if "phone" in c.lower())
    rows = []
    for suffix in ids:
        rows.append({
            "candidateId": suffix,
            "name": f"Smoke Test {suffix}",
            "email": f"smoke.{suffix.lower()}@example.com",
            phone_col: "9999999999",
        })
    df = pd.concat([df, pd.DataFrame(rows)], ignore_index=True)
    df.to_excel(path, index=False)


# ---------------------------------------------------------------- run


def run():
    mod = load_module()
    client = mod.app.test_client()

    # --- test settings: disable access window, short duration -----------
    write_json(UPLOADS / "test_settings.json", {
        "durationMinutes": 2,
        "questionLimit": 60,
        "strictMode": True,
        "recordVideo": False,
        "cameraRequired": False,
        "warningLimit": 10,
        "passPercentage": 50,
        "accessWindowEnabled": False,
        "accessStartAt": "",
        "accessWindowMinutes": 30,
    })
    mod.QUESTION_CACHE["key"] = None  # drop any cached questions

    add_test_candidates(["ZZSMOKE01", "ZZSMOKE02"])

    email1 = "smoke.zzsmoke01@example.com"
    email2 = "smoke.zzsmoke02@example.com"
    attempt1 = f"attempt-smoke-{uuid.uuid4().hex[:8]}"
    attempt2 = f"attempt-smoke-{uuid.uuid4().hex[:8]}"

    # --- public endpoints ----------------------------------------------
    r = client.get("/")
    check("GET / health", r.status_code == 200, str(r.status_code))

    r = client.get("/test-settings")
    check("GET /test-settings", r.status_code == 200 and "durationMinutes" in r.get_json())

    r = client.get("/test-access")
    check("GET /test-access", r.status_code == 200)

    r = client.get("/results")
    check("GET /results blocked without admin session", r.status_code == 401, str(r.status_code))

    # --- captcha + login --------------------------------------------------
    r = client.get("/captcha")
    cap = r.get_json()
    check("GET /captcha", r.status_code == 200 and cap.get("captchaId"), "")

    r = client.post("/login", json={
        "captchaId": cap["captchaId"], "captchaAnswer": "WRONG",
        "candidateId": "ZZSMOKE01", "email": email1,
    })
    check("login rejects wrong captcha", r.status_code == 400, r.get_json().get("message", ""))

    r = client.get("/captcha")
    cap = r.get_json()
    real_code = mod.CAPTCHA_STORE[cap["captchaId"]]["code"]

    r = client.post("/login", json={
        "captchaId": cap["captchaId"], "captchaAnswer": real_code,
        "candidateId": "ZZSMOKE01", "email": "nobody@example.com",
    })
    check("login rejects unknown candidate", r.status_code == 401)

    r = client.get("/captcha")
    cap = r.get_json()
    real_code = mod.CAPTCHA_STORE[cap["captchaId"]]["code"]
    r = client.post("/login", json={
        "captchaId": cap["captchaId"], "captchaAnswer": real_code,
        "candidateId": "zzsmoke01", "email": email1.upper(),
    })
    body = r.get_json()
    token1 = body.get("sessionToken", "")
    check("login succeeds for valid candidate (case-insensitive)",
          r.status_code == 200 and bool(token1), body.get("message", ""))

    r = client.get("/captcha")
    cap = r.get_json()
    real_code = mod.CAPTCHA_STORE[cap["captchaId"]]["code"]
    r = client.post("/login", json={
        "captchaId": cap["captchaId"], "captchaAnswer": real_code,
        "candidateId": "ZZSMOKE02", "email": email2,
    })
    token2 = r.get_json().get("sessionToken", "")
    check("second candidate can log in", r.status_code == 200 and bool(token2))

    # --- attempt lifecycle ----------------------------------------------
    r = client.post("/attempt/start", json={
        "email": email1, "candidateId": "ZZSMOKE01",
        "attemptId": attempt1, "sessionToken": token1,
    })
    body = r.get_json()
    check("attempt/start creates timed attempt",
          r.status_code == 200 and bool(body.get("endTime")), str(body))

    r = client.post("/attempt/start", json={
        "email": email1, "candidateId": "ZZSMOKE01",
        "attemptId": attempt1, "sessionToken": token1,
    })
    check("attempt/start is idempotent for same open attempt",
          r.status_code == 200 and r.get_json().get("endTime") == body.get("endTime"))

    r = client.post("/attempt/start", json={
        "email": email1, "candidateId": "ZZSMOKE01",
        "attemptId": "attempt-forged", "sessionToken": token1,
    })
    check("attempt/start rejects forged attempt id", r.status_code == 403)

    r = client.post("/attempt/start", json={
        "email": email1, "candidateId": "ZZSMOKE01",
        "attemptId": attempt2, "sessionToken": "deadbeef",
    })
    check("attempt/start rejects stale session token", r.status_code == 401)

    # --- questions -------------------------------------------------------
    r = client.get("/questions", query_string={
        "email": email1, "attemptId": attempt1, "sessionToken": token1,
    })
    qbody = r.get_json() or {}
    questions = qbody.get("questions", [])
    check("GET /questions returns shuffled paper without answers",
          r.status_code == 200 and len(questions) > 0
          and all("answer" not in q for q in questions),
          f"{len(questions)} questions, timeRemaining={qbody.get('timeRemaining')}")

    check("GET /questions returns server time remaining",
          isinstance(qbody.get("timeRemaining"), int) and qbody["timeRemaining"] > 0)

    r = client.get("/questions", query_string={
        "email": email1, "attemptId": attempt1, "sessionToken": "deadbeef",
    })
    check("GET /questions rejects invalid session token", r.status_code == 401)

    # --- auto-save -------------------------------------------------------
    full_questions = mod.load_questions()
    by_id = {str(q.get("id")): q for q in full_questions}
    target = questions[0]
    qid = str(target.get("id"))
    correct_text = by_id.get(qid, {}).get("answer", "")

    r = client.post("/save-answer", json={
        "email": email1, "attemptId": attempt1, "sessionToken": token1,
        "questionIndex": "0", "questionId": qid, "answer": correct_text,
    })
    check("save-answer stores a correct answer",
          r.status_code == 200 and isinstance(r.get_json().get("timeRemaining"), int),
          str(r.get_json()))

    r = client.post("/save-answer", json={
        "email": email1, "attemptId": attempt1, "sessionToken": "deadbeef",
        "questionIndex": "1", "questionId": qid, "answer": "x",
    })
    check("save-answer rejects stale session token", r.status_code == 401)

    r = client.post("/save-answer", json={
        "email": email1, "attemptId": "attempt-forged", "sessionToken": token1,
        "questionIndex": "1", "questionId": qid, "answer": "x",
    })
    check("save-answer rejects forged attempt id", r.status_code == 403)

    r = client.post("/heartbeat", json={
        "email": email1, "attemptId": attempt1, "sessionToken": token1,
        "warningCount": 0, "answeredCount": 1,
    })
    check("heartbeat updates live status", r.status_code == 200
          and r.get_json().get("terminated") is False)

    # --- grace period (candidate 2) --------------------------------------
    r = client.post("/attempt/start", json={
        "email": email2, "candidateId": "ZZSMOKE02",
        "attemptId": attempt2, "sessionToken": token2,
    })
    check("candidate 2 attempt starts", r.status_code == 200)

    attempts = mod.load_attempts()
    attempts[email2]["endTime"] = (datetime.now() - timedelta(seconds=30)).isoformat()
    mod.save_attempts(attempts)

    qid2 = str(questions[1].get("id"))
    correct2 = by_id.get(qid2, {}).get("answer", "")
    r = client.post("/save-answer", json={
        "email": email2, "attemptId": attempt2, "sessionToken": token2,
        "questionIndex": "1", "questionId": qid2, "answer": correct2,
    })
    check("save-answer succeeds within 1-minute grace period",
          r.status_code == 200, str(r.get_json()))

    r = client.post("/submit", json={
        "email": email2, "candidateId": "ZZSMOKE02", "attemptId": attempt2,
        "name": "Smoke Test ZZSMOKE02", "phone": "9999999999",
        "answers": {}, "answersByQuestionId": {qid2: correct2},
    })
    body = r.get_json() or {}
    check("submission inside grace period is not flagged late",
          r.status_code == 200 and body.get("lateSubmission") is False, str(body))

    # --- hard expiry (candidate 1) ---------------------------------------
    attempts = mod.load_attempts()
    attempts[email1]["endTime"] = (datetime.now() - timedelta(minutes=5)).isoformat()
    # Backdate the earlier auto-saved answer so it counts as in-time work.
    attempts[email1]["savedAnswers"]["0"]["savedAt"] = (
        datetime.now() - timedelta(minutes=6)
    ).isoformat()
    mod.save_attempts(attempts)

    r = client.post("/save-answer", json={
        "email": email1, "attemptId": attempt1, "sessionToken": token1,
        "questionIndex": "2", "questionId": str(questions[2].get("id")),
        "answer": "late answer that must be rejected",
    })
    check("save-answer blocked after deadline (410)", r.status_code == 410,
          f"status={r.status_code}")

    r = client.post("/submit", json={
        "email": email1, "candidateId": "ZZSMOKE01", "attemptId": attempt1,
        "name": "Smoke Test ZZSMOKE01", "phone": "9999999999",
        "answers": {
            "2": "late answer injected in payload",
        },
    })
    body = r.get_json() or {}
    check("late submission only counts pre-deadline saved answers",
          r.status_code == 200 and body.get("lateSubmission") is True
          and body.get("score", 0) >= 1, str(body))

    attempts = mod.load_attempts()
    entry = attempts.get(email1, {})
    check("late submission recorded in attempts.json",
          entry.get("lateSubmission") is True and entry.get("submittedAt")
          and "2" not in entry.get("savedAnswers", {}))

    r = client.post("/submit", json={
        "email": email1, "candidateId": "ZZSMOKE01", "attemptId": attempt1,
        "name": "Smoke Test ZZSMOKE01", "phone": "9999999999", "answers": {},
    })
    check("double submission rejected", r.status_code == 403)

    r = client.post("/attempt/start", json={
        "email": email1, "candidateId": "ZZSMOKE01",
        "attemptId": f"attempt-smoke-{uuid.uuid4().hex[:6]}", "sessionToken": token1,
    })
    check("cannot restart test after submission", r.status_code == 403,
          r.get_json().get("message", ""))

    # --- admin endpoints ---------------------------------------------------
    r = client.post("/admin/login", json={"email": "admin@test.com", "password": "nope"})
    check("admin login rejects bad password", r.status_code == 401)

    r = client.post("/admin/login", json={
        "email": "admin@test.com",
        "password": (BACKEND / "admin_password.txt").read_text().strip(),
    })
    check("admin login succeeds", r.status_code == 200)

    r = client.get("/admin/session")
    check("admin session endpoint", r.status_code == 200)

    r = client.get("/attempts")
    rows = r.get_json() if r.status_code == 200 else []
    smoke_rows = [row for row in rows if str(row.get("candidateId", "")).startswith("ZZSMOKE")]
    check("admin /attempts lists candidates with statuses",
          r.status_code == 200 and len(rows) > 0
          and {row.get("status") for row in smoke_rows} == {"Submitted"},
          f"{len(rows)} rows; smoke statuses={[row.get('status') for row in smoke_rows]}")

    r = client.get("/results")
    results = r.get_json() if r.status_code == 200 else []
    smoke_results = [row for row in results if str(row.get("email", "")).startswith("smoke.zzsmoke")]
    check("admin /results shows both smoke submissions",
          r.status_code == 200 and len(smoke_results) == 2,
          f"{len(smoke_results)} smoke rows")
    late_row = next((row for row in smoke_results
                     if row.get("email") == email1), {})
    check("late-submission warning stored in result row",
          "Submitted after time limit" in str(late_row.get("warnings", "")),
          str(late_row.get("warnings", ""))[:80])
    check("late result scored only the pre-deadline answer",
          late_row.get("answered") == 1 and late_row.get("score") == late_row.get("answered"),
          f"answered={late_row.get('answered')} score={late_row.get('score')}")
    ontime_row = next((row for row in smoke_results if row.get("email") == email2), {})
    check("grace-period result scored normally",
          ontime_row.get("answered") == 1 and ontime_row.get("score") == 1,
          f"answered={ontime_row.get('answered')} score={ontime_row.get('score')}")

    r = client.get("/results/download/csv")
    check("GET /results/download/csv", r.status_code == 200)

    r = client.get("/results/download/json")
    check("results download rejects unsupported format", r.status_code == 400)

    r = client.get("/proctoring")
    check("admin /proctoring reports endpoint", r.status_code == 200)

    r = client.post("/admin/logout")
    check("admin logout", r.status_code == 200)

    r = client.get("/results")
    check("results again blocked after admin logout", r.status_code == 401)


def main():
    backup_dir = backup()
    try:
        run()
    finally:
        restore(backup_dir)
    failures = [name for status, name, _ in RESULTS if status == "FAIL"]
    print()
    print(f"TOTAL {len(RESULTS)} checks, {len(failures)} failed")
    if failures:
        print("Failed checks:")
        for name in failures:
            print(f"  - {name}")
    sys.exit(1 if failures else 0)


if __name__ == "__main__":
    main()
