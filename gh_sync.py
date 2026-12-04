"""gh_sync.py - tiny GitHub Contents-API helper so the Streamlit app can load/commit the master."""
import base64

import requests

API = "https://api.github.com"


def _h(token, raw=False):
    return {"Authorization": f"Bearer {token}", "X-GitHub-Api-Version": "2022-11-28",
            "Accept": "application/vnd.github.raw+json" if raw else "application/vnd.github+json"}


def download_master(repo: str, path: str, token: str, branch: str = "main") -> bytes:
    r = requests.get(f"{API}/repos/{repo}/contents/{path}", params={"ref": branch}, headers=_h(token, raw=True), timeout=120)
    r.raise_for_status()
    return r.content


def commit_master(repo: str, path: str, content: bytes, message: str, token: str, branch: str = "main"):
    meta = requests.get(f"{API}/repos/{repo}/contents/{path}", params={"ref": branch}, headers=_h(token), timeout=60)
    sha = meta.json().get("sha") if meta.status_code == 200 else None
    body = {"message": message, "branch": branch, "content": base64.b64encode(content).decode()}
    if sha:
        body["sha"] = sha
    r = requests.put(f"{API}/repos/{repo}/contents/{path}", json=body, headers=_h(token), timeout=300)
    r.raise_for_status()
    return r.json()["commit"]["html_url"]
