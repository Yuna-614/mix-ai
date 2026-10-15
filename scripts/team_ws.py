"""팀워크스페이스(team-workspace-msju.vercel.app) API 헬퍼.

사용:
  python3 scripts/team_ws.py list                 # 내 업무 목록(JSON) 출력
  python3 scripts/team_ws.py add tasks.json       # [{title, brandId, subTag, scheduledDate, due, shared, description}] 등록
  python3 scripts/team_ws.py upsert tasks.json    # 중복이면 건너뛰거나 세부 내용만 추가, 새 업무면 등록

비밀번호는 환경변수 TEAM_WS_PASSWORD 에서만 읽고 출력하지 않는다.
로그인 아이디는 환경변수 TEAM_WS_MEMBER (기본값 yoonseo).
add: 같은 진행일(scheduledDate)에 같은 제목(공백·대소문자 무시)의 업무가 있으면 건너뛴다.
upsert: matchId(TASK-xxxx)를 주면 그 업무로, 없으면 진행일 ±3일 안의 미완료 내 업무(완료 업무는 같은 날만) 중 제목이 비슷하면 같은 업무로 본다.
  - 새 세부 내용(description)이 있으면 기존 설명 끝에 "[추가 날짜]"로 덧붙인다(내가 만든 업무만).
  - 세부 내용이 없거나 이미 들어 있으면 건너뛴다.
"""
import datetime
import difflib
import http.cookiejar
import json
import os
import sys
import urllib.request

BASE = "https://team-workspace-msju.vercel.app"
MEMBER = os.environ.get("TEAM_WS_MEMBER", "yoonseo")


def opener():
    jar = http.cookiejar.CookieJar()
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    body = json.dumps({"memberId": MEMBER, "password": os.environ["TEAM_WS_PASSWORD"], "remember": True}).encode()
    req = urllib.request.Request(f"{BASE}/api/auth", data=body, headers={"Content-Type": "application/json"})
    op.open(req, timeout=30).read()
    return op


def list_tasks(op):
    return json.load(op.open(f"{BASE}/api/tasks", timeout=60))["tasks"]


def norm(s):
    return "".join(s.lower().split())


def add_tasks(op, items):
    existing = {(t.get("scheduledDate"), norm(t["title"])) for t in list_tasks(op) if not t.get("archived")}
    for it in items:
        key = (it.get("scheduledDate"), norm(it["title"]))
        if key in existing:
            print("SKIP", it["scheduledDate"], it["title"])
            continue
        req = urllib.request.Request(
            f"{BASE}/api/tasks",
            data=json.dumps(it).encode(),
            headers={"Content-Type": "application/json"},
        )
        task = json.load(op.open(req, timeout=60))["task"]
        existing.add(key)
        print("ADD ", task["taskId"], task["scheduledDate"], task["title"])


def similar(a, b):
    a, b = norm(a), norm(b)
    if not a or not b:
        return False
    if a in b or b in a:
        return True
    return difflib.SequenceMatcher(None, a, b).ratio() >= 0.75


def days_apart(d1, d2):
    if not d1 or not d2:
        return 0
    return abs((datetime.date.fromisoformat(d1) - datetime.date.fromisoformat(d2)).days)


def find_match(tasks, it):
    if it.get("matchId"):
        return next((t for t in tasks if it["matchId"] in (t["taskId"], t["id"])), None)
    date = it.get("scheduledDate")
    for t in tasks:
        if t.get("archived"):
            continue
        if MEMBER not in (t.get("owner"), t.get("assignee1"), t.get("assignee2")):
            continue
        gap = days_apart(t.get("scheduledDate") or t.get("due"), date)
        if t["status"] == "done" and gap != 0:
            continue
        if gap <= 3 and similar(t["title"], it["title"]):
            return t
    return None


def patch_task(op, task_id, patch):
    req = urllib.request.Request(
        f"{BASE}/api/tasks/{task_id}",
        data=json.dumps(patch).encode(),
        headers={"Content-Type": "application/json"},
        method="PATCH",
    )
    return json.load(op.open(req, timeout=60))["task"]


def upsert_tasks(op, items):
    tasks = [t for t in list_tasks(op) if not t.get("archived")]
    today = datetime.date.today().isoformat()
    for it in items:
        match = find_match(tasks, it)
        if not match:
            body = {k: v for k, v in it.items() if k != "matchId"}
            req = urllib.request.Request(
                f"{BASE}/api/tasks",
                data=json.dumps(body).encode(),
                headers={"Content-Type": "application/json"},
            )
            task = json.load(op.open(req, timeout=60))["task"]
            tasks.append(task)
            print("ADD ", task["taskId"], task["scheduledDate"], task["title"])
            continue
        detail = (it.get("description") or "").strip()
        current = match.get("description") or ""
        if not detail or norm(detail) in norm(current):
            print("SKIP", match["taskId"], match["title"], "(중복)")
            continue
        if match.get("owner") != MEMBER:
            print("SKIP", match["taskId"], match["title"], "(다른 사람 업무라 세부 내용 추가 안 함)")
            continue
        new_desc = (current + "\n\n" if current else "") + f"[추가 {today}] {detail}"
        task = patch_task(op, match["id"], {"description": new_desc})
        match["description"] = task["description"]
        print("DETAIL", task["taskId"], task["title"])


if __name__ == "__main__":
    op = opener()
    if sys.argv[1] == "list":
        json.dump(list_tasks(op), sys.stdout, ensure_ascii=False)
    elif sys.argv[1] == "add":
        add_tasks(op, json.load(open(sys.argv[2], encoding="utf-8")))
    elif sys.argv[1] == "upsert":
        upsert_tasks(op, json.load(open(sys.argv[2], encoding="utf-8")))
