"""팀워크스페이스(team-workspace-msju.vercel.app) API 헬퍼.

사용:
  python3 scripts/team_ws.py list                 # 내 업무 목록(JSON) 출력
  python3 scripts/team_ws.py add tasks.json       # [{title, brandId, subTag, scheduledDate, due, shared, memo}] 등록

비밀번호는 환경변수 TEAM_WS_PASSWORD 에서만 읽고 출력하지 않는다.
같은 진행일(scheduledDate)에 같은 제목(공백·대소문자 무시)의 업무가 있으면 건너뛴다.
"""
import http.cookiejar
import json
import os
import sys
import urllib.request

BASE = "https://team-workspace-msju.vercel.app"


def opener():
    jar = http.cookiejar.CookieJar()
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    body = json.dumps({"memberId": "yoonseo", "password": os.environ["TEAM_WS_PASSWORD"], "remember": True}).encode()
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


if __name__ == "__main__":
    op = opener()
    if sys.argv[1] == "list":
        json.dump(list_tasks(op), sys.stdout, ensure_ascii=False)
    elif sys.argv[1] == "add":
        add_tasks(op, json.load(open(sys.argv[2], encoding="utf-8")))
