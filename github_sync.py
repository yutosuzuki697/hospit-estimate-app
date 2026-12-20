import base64
import json
import os
import urllib.error
import urllib.parse
import urllib.request
import streamlit as st


def _get_github_config() -> tuple[str, str, str] | None:
    """Secrets または環境変数から GitHub 設定を取得する"""
    token = ""
    repo = ""
    branch = "main"

    try:
        if "GITHUB_TOKEN" in st.secrets:
            token = st.secrets["GITHUB_TOKEN"]
            repo = st.secrets.get("GITHUB_REPO", "")
            branch = st.secrets.get("GITHUB_BRANCH", "main")
    except Exception:
        pass

    token = token or os.environ.get("GITHUB_TOKEN", "")
    repo = repo or os.environ.get("GITHUB_REPO", "")
    branch = branch or os.environ.get("GITHUB_BRANCH", "main")

    if not token or not repo:
        return None
    return token, repo, branch


def sync_file_to_github(local_path: str, commit_message: str | None = None) -> bool:
    """
    ローカルに保存されたファイルを GitHub リポジトリの同じパスへ自動コミットする。
    Secrets が未設定（ローカル開発時など）の場合は何もせず True を返す。
    """
    cfg = _get_github_config()
    if cfg is None:
        return True

    if not os.path.exists(local_path):
        return False

    token, repo, branch = cfg
    # Windowsのバックスラッシュ（\）をGitHub用のスラッシュ（/）に統一
    repo_path = local_path.replace("\\", "/").lstrip("./")
    # ★ 日本語ファイル名をURLエンコードして ascii エラーを防ぐ
    encoded_path = urllib.parse.quote(repo_path, safe="/")
    api_url = f"https://api.github.com/repos/{repo}/contents/{encoded_path}"

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "HOSPIT-Orbit-Sync",
    }

    # 1. 既存ファイルの SHA（更新時に必須のハッシュ値）を取得
    sha = None
    get_url = f"{api_url}?ref={urllib.parse.quote(branch)}"
    req_get = urllib.request.Request(get_url, headers=headers, method="GET")
    try:
        with urllib.request.urlopen(req_get, timeout=15) as res:
            data = json.loads(res.read().decode("utf-8"))
            sha = data.get("sha")
    except urllib.error.HTTPError as e:
        if e.code != 404:
            st.warning(f"GitHub同期確認エラー ({repo_path}): HTTP {e.code}")
            return False
    except Exception as e:
        st.warning(f"GitHub同期通信エラー ({repo_path}): {e}")
        return False

    # 2. ローカルファイルを読み込んで Base64 エンコード
    with open(local_path, "rb") as f:
        content_b64 = base64.b64encode(f.read()).decode("utf-8")

    payload = {
        "message": commit_message or f"Auto-sync {repo_path}",
        "content": content_b64,
        "branch": branch,
    }
    if sha:
        payload["sha"] = sha

    # 3. GitHub API (PUT) でファイルを作成・更新
    body = json.dumps(payload).encode("utf-8")
    req_put = urllib.request.Request(
        api_url,
        data=body,
        headers={**headers, "Content-Type": "application/json"},
        method="PUT",
    )
    try:
        with urllib.request.urlopen(req_put, timeout=20) as res:
            return res.status in (200, 201)
    except urllib.error.HTTPError as e:
        err_detail = e.read().decode("utf-8", errors="ignore")
        st.warning(f"GitHubへの保存同期に失敗しました ({repo_path}): {e.code} {err_detail}")
        return False
    except Exception as e:
        st.warning(f"GitHubへの保存同期に失敗しました ({repo_path}): {e}")
        return False


def fetch_file_from_github(local_path: str) -> bytes | None:
    """
    ローカルにファイルが無い場合、GitHub リポジトリから該当ファイルのバイナリを取得する。
    """
    if os.path.exists(local_path):
        with open(local_path, "rb") as f:
            return f.read()

    cfg = _get_github_config()
    if cfg is None:
        return None

    token, repo, branch = cfg
    repo_path = local_path.replace("\\", "/").lstrip("./")
    encoded_path = urllib.parse.quote(repo_path, safe="/")
    api_url = f"https://api.github.com/repos/{repo}/contents/{encoded_path}?ref={urllib.parse.quote(branch)}"

    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github.raw+json",
        "X-GitHub-Api-Version": "2022-11-28",
        "User-Agent": "HOSPIT-Orbit-Sync",
    }

    req = urllib.request.Request(api_url, headers=headers, method="GET")
    try:
        with urllib.request.urlopen(req, timeout=20) as res:
            return res.read()
    except Exception:
        return None