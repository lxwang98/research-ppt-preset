# -*- coding: utf-8 -*-
"""第二次 API 推送：元数据页字数上限调整；并把 v1.2.0 tag 移到新 commit。"""
import base64
import json
import os
import subprocess
import sys
import urllib.request

REPO = "lxwang98/research-ppt-preset"
OWNER, NAME = REPO.split("/")
AUTHOR = {"name": "lxwang98", "email": "lxwang98@users.noreply.github.com"}
CWD = r"D:\dsh-bundles\research-ppt-preset"


def git(*a, binary=False):
    r = subprocess.run(["git"] + list(a), capture_output=True, cwd=CWD)
    if r.returncode:
        raise SystemExit(r.stderr.decode("utf-8", "replace"))
    return r.stdout if binary else r.stdout.decode("utf-8", "replace")


def tok():
    p = subprocess.run(["git", "credential", "fill"], input="protocol=https\nhost=github.com\n\n",
                       capture_output=True, text=True,
                       env={**os.environ, "GIT_TERMINAL_PROMPT": "0", "GCM_INTERACTIVE": "never"})
    for ln in p.stdout.splitlines():
        if ln.startswith("password="):
            return ln.split("=", 1)[1]
    raise SystemExit("no cred")


T = tok()


def api(path, method="GET", data=None):
    req = urllib.request.Request("https://api.github.com" + path, method=method)
    req.add_header("Authorization", "Bearer " + T)
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("User-Agent", "dsh-agent")
    body = json.dumps(data).encode() if data is not None else None
    if body:
        req.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(req, body, timeout=60) as r:
            raw = r.read().decode()
            return r.status, (json.loads(raw) if raw else {})
    except urllib.error.HTTPError as e:
        return e.code, json.loads(e.read().decode() or "{}")


HEAD, PARENT = git("rev-parse", "HEAD").strip(), git("rev-parse", "HEAD~1").strip()
MSG = git("log", "-1", "--format=%B", HEAD).rstrip() + "\n"

st, ref = api(f"/repos/{OWNER}/{NAME}/git/ref/heads/main")
remote_parent = ref["object"]["sha"]
# 远端 main 已是我上次用 API 建的 commit，其 tree 应与本地 PARENT 的 tree 相同
st, rc = api(f"/repos/{OWNER}/{NAME}/git/commits/{remote_parent}")
if st != 200:
    print("cannot read remote commit", st, rc)
    sys.exit(1)
remote_tree = rc["tree"]["sha"]
local_parent_tree = git("rev-parse", PARENT + "^{tree}").strip()
print("remote tree:", remote_tree[:10], "local parent tree:", local_parent_tree[:10])
if remote_tree != local_parent_tree:
    print("!! trees differ, abort")
    sys.exit(1)

entries = []
for line in git("diff", "--name-status", "--no-renames", PARENT, HEAD).strip().splitlines():
    status, path = line.split("\t")
    if status not in ("M", "A"):
        continue
    blob = git("cat-file", "-p", f"{HEAD}:{path}", binary=True)
    mode = git("ls-tree", HEAD, "--", path).split()[0]
    st, r = api(f"/repos/{OWNER}/{NAME}/git/blobs", "POST",
                {"content": base64.b64encode(blob).decode(), "encoding": "base64"})
    entries.append({"path": path, "mode": mode, "type": "blob", "sha": r["sha"]})
    print("blob", path, len(blob))

st, tree = api(f"/repos/{OWNER}/{NAME}/git/trees", "POST",
               {"base_tree": remote_tree, "tree": entries})
st, commit = api(f"/repos/{OWNER}/{NAME}/git/commits", "POST",
                 {"message": MSG, "tree": tree["sha"], "parents": [remote_parent],
                  "author": AUTHOR, "committer": AUTHOR})
print("commit", commit["sha"])
st, r = api(f"/repos/{OWNER}/{NAME}/git/refs/heads/main", "PATCH",
            {"sha": commit["sha"], "force": False})
print("main ref:", st)

st, t = api(f"/repos/{OWNER}/{NAME}/git/tags", "POST",
            {"tag": "v1.2.0", "message": "1.2.0", "object": commit["sha"], "type": "commit"})
st, r2 = api(f"/repos/{OWNER}/{NAME}/git/refs/tags/v1.2.0", "PATCH",
             {"sha": t["sha"], "force": True})
print("tag moved:", st, r2.get("ref"))
