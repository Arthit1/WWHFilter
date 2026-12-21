
import base64
import json
from datetime import datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from zoneinfo import ZoneInfo
from urllib.parse import quote

import requests
import streamlit as st

from processor import load_accessory_master


MASTER_FILE = "masters/accessory_master.xlsx"
INFO_FILE = "masters/master_info.json"
TIMEZONE = ZoneInfo("Asia/Bangkok")


class GitHubError(RuntimeError):
    def __init__(self, status_code, detail):
        self.status_code = status_code
        super().__init__(f"GitHub API error {status_code}: {detail}")


def github_config():
    return {
        "owner": st.secrets["GITHUB_OWNER"],
        "repo": st.secrets["GITHUB_REPO"],
        "branch": st.secrets.get("GITHUB_BRANCH", "main"),
        "token": st.secrets["GITHUB_TOKEN"],
    }


def github_request(
    method, path, *, scope="contents", accept="application/vnd.github+json", raw=False, **kwargs
):
    config = github_config()

    endpoint = f"{scope}/{quote(path, safe='/')}" if scope else quote(path, safe="/")
    url = (
        "https://api.github.com/repos/"
        f"{quote(config['owner'], safe='')}/"
        f"{quote(config['repo'], safe='')}/{endpoint}"
    )

    headers = {
        "Authorization": f"Bearer {config['token']}",
        "Accept": accept,
        "X-GitHub-Api-Version": "2022-11-28",
    }

    response = requests.request(
        method,
        url,
        headers=headers,
        timeout=45,
        **kwargs,
    )

    if not response.ok:
        raise GitHubError(response.status_code, response.text[:500])

    return response.content if raw else response.json()


def get_github_file(path, *, ref=None):
    params = {"ref": ref or github_config()["branch"]}
    result = github_request(
        "GET", path, params=params, accept="application/vnd.github.object+json"
    )
    if result.get("type") != "file":
        raise ValueError(f"Not a file: {path}")

    if result.get("encoding") == "none":
        content = github_request(
            "GET", path, params=params, accept="application/vnd.github.raw+json", raw=True
        )
    else:
        content = base64.b64decode(result.get("content") or "")
    if not content:
        raise ValueError(f"Unable to read GitHub file: {path}")
    return content, result["sha"]


def get_master():
    content, _ = get_github_file(MASTER_FILE)
    return content


def get_master_revision() -> tuple[bytes, str, str]:
    """Get the workbook from the latest commit that changed the Master on this branch."""
    commits = github_request(
        "GET",
        "commits",
        scope="",
        params={"sha": github_config()["branch"], "path": MASTER_FILE, "per_page": 1},
    )
    if not commits:
        raise ValueError(f"ไม่พบประวัติ commit ของ {MASTER_FILE}")

    commit = commits[0]
    sha = commit["sha"]
    content, _ = get_github_file(MASTER_FILE, ref=sha)
    return content, sha, commit["html_url"]


def get_master_info():
    try:
        content, _ = get_github_file(INFO_FILE)
    except GitHubError as error:
        if error.status_code != 404:
            raise
        return {"filename": Path(MASTER_FILE).name, "updated_at": "-", "updated_by": "-"}
    return json.loads(content.decode("utf-8-sig"))


def update_github_file(path, content, message, sha):
    config = github_config()

    payload = {
        "message": message,
        "branch": config["branch"],
        "content": base64.b64encode(
            content
        ).decode("ascii"),
        "sha": sha,
    }

    return github_request(
        "PUT",
        path,
        json=payload,
    )


def validate_master(new_content):
    # Accept either supported Master layout and apply the processor's lookup validation.
    with TemporaryDirectory(prefix="validate_ams_master_") as directory:
        candidate = Path(directory) / Path(MASTER_FILE).name
        candidate.write_bytes(new_content)
        if not load_accessory_master(candidate, require_accessory_column=True):
            raise ValueError("ไฟล์ Master ไม่มีรายการทรัพย์สิน")

    return True


def update_master(uploaded_file, updated_by="Admin"):
    new_content = uploaded_file.getvalue()
    branch = github_config()["branch"]
    ref_path = f"refs/heads/{branch}"
    tip = github_request("GET", f"ref/heads/{branch}", scope="git")["object"]["sha"]
    validate_master(new_content)

    metadata = {
        "filename": uploaded_file.name,
        "updated_at": datetime.now(TIMEZONE).strftime("%d/%m/%Y %H:%M:%S"),
        "updated_by": updated_by,
    }
    base_commit = github_request("GET", f"commits/{tip}", scope="git")
    workbook_blob = github_request(
        "POST", "blobs", scope="git",
        json={"encoding": "base64", "content": base64.b64encode(new_content).decode("ascii")},
    )
    tree = github_request(
        "POST", "trees", scope="git",
        json={
            "base_tree": base_commit["tree"]["sha"],
            "tree": [
                {"path": MASTER_FILE, "mode": "100644", "type": "blob", "sha": workbook_blob["sha"]},
                {
                    "path": INFO_FILE, "mode": "100644", "type": "blob",
                    "content": json.dumps(metadata, ensure_ascii=False, indent=2),
                },
            ],
        },
    )
    commit = github_request(
        "POST", "commits", scope="git",
        json={
            "message": f"Update accessory master: {uploaded_file.name}",
            "parents": [tip],
            "tree": tree["sha"],
        },
    )
    github_request(
        "PATCH", ref_path, scope="git", json={"sha": commit["sha"], "force": False}
    )
    return metadata
