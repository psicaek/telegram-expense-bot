import os
from pathlib import Path
import requests
from requests.auth import HTTPBasicAuth


def _auth():
    return HTTPBasicAuth(
        os.environ["NEXTCLOUD_USER"],
        os.environ["NEXTCLOUD_APP_PASSWORD"],
    )


def _dav_base() -> str:
    base = os.environ["NEXTCLOUD_URL"].rstrip("/")
    user = os.environ["NEXTCLOUD_USER"]
    folder = os.environ.get("NEXTCLOUD_FOLDER", "Expenses").strip("/")
    return f"{base}/remote.php/dav/files/{user}/{folder}"


def ensure_nextcloud_folders() -> None:
    auth = _auth()
    base = _dav_base()
    requests.request("MKCOL", base, auth=auth, timeout=15)
    requests.request("MKCOL", f"{base}/receipts", auth=auth, timeout=15)


def upload_to_nextcloud(local_path: Path, remote_subpath: str) -> None:
    url = f"{_dav_base()}/{remote_subpath.lstrip('/')}"
    with open(local_path, "rb") as f:
        resp = requests.put(url, data=f, auth=_auth(), timeout=30)
    resp.raise_for_status()