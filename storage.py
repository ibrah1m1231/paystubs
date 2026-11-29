"""Where the website keeps the running time-cards workbooks.

Two places it can save them:

* A private GitHub repository (recommended on Render's free plan, whose disk
  is wiped on every restart). Set these environment variables:
      DATA_REPO     owner/name of a PRIVATE repo, e.g. ibrah1m1231/paystubs-data
      GITHUB_TOKEN  a fine-grained token with "Contents: Read and write" on it
  Every save is a commit, so every past version stays in that repo's history.

* A folder on this computer's disk (the default; fine when the site runs on
  your own laptop). DATA_DIR picks the folder (default: ./data). On Render this
  only survives restarts if a persistent disk is mounted at DATA_DIR.
"""
import base64
import json
import os
import urllib.error
import urllib.parse
import urllib.request

BASE = os.path.dirname(os.path.abspath(__file__))


class StorageError(RuntimeError):
    pass


class DiskStore:
    kind = "disk"

    def __init__(self, folder):
        self.folder = folder
        os.makedirs(folder, exist_ok=True)

    def _path(self, name):
        return os.path.join(self.folder, os.path.basename(name))

    def get(self, name):
        p = self._path(name)
        if not os.path.isfile(p):
            return None
        with open(p, "rb") as fh:
            return fh.read()

    def put(self, name, data, message=""):
        p = self._path(name)
        tmp = p + ".tmp"
        with open(tmp, "wb") as fh:
            fh.write(data)
        os.replace(tmp, p)

    def delete(self, name, message=""):
        p = self._path(name)
        if os.path.isfile(p):
            os.remove(p)

    @property
    def persistent(self):
        # Render's free plan has no lasting disk unless one is mounted at DATA_DIR.
        return not (os.environ.get("RENDER") and not os.environ.get("DATA_DIR"))

    def where(self):
        return f"the folder {self.folder}"


class GitHubStore:
    kind = "github"
    persistent = True

    def __init__(self, repo, token, folder="timecards", branch=None,
                 api=os.environ.get("GITHUB_API", "https://api.github.com")):
        self.repo, self.token, self.folder, self.branch = repo, token, folder, branch
        self.api = api.rstrip("/")

    def _url(self, name):
        path = urllib.parse.quote(f"{self.folder}/{os.path.basename(name)}")
        url = f"{self.api}/repos/{self.repo}/contents/{path}"
        if self.branch:
            url += "?ref=" + urllib.parse.quote(self.branch)
        return url

    def _req(self, method, url, body=None, accept="application/vnd.github+json"):
        headers = {"Authorization": f"Bearer {self.token}", "Accept": accept,
                   "X-GitHub-Api-Version": "2022-11-28", "User-Agent": "payroll-tools"}
        data = None
        if body is not None:
            data = json.dumps(body).encode()
            headers["Content-Type"] = "application/json"
        req = urllib.request.Request(url, data=data, method=method, headers=headers)
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                return r.status, r.read()
        except urllib.error.HTTPError as e:
            return e.code, e.read()
        except urllib.error.URLError as e:
            raise StorageError(f"Couldn't reach GitHub: {e.reason}")

    def _fail(self, what, status, body):
        try:
            msg = json.loads(body).get("message", "")
        except Exception:
            msg = body[:200].decode(errors="replace") if body else ""
        hint = ""
        if status in (401, 403):
            hint = " (check GITHUB_TOKEN: it needs Contents read/write on " + self.repo + ")"
        elif status == 404:
            hint = " (check DATA_REPO=" + self.repo + " and that the token can see it)"
        raise StorageError(f"GitHub {what} failed: {status} {msg}{hint}")

    def _sha(self, name):
        status, body = self._req("GET", self._url(name))
        if status == 404:
            return None
        if status != 200:
            self._fail("read", status, body)
        return json.loads(body)["sha"]

    def get(self, name):
        status, body = self._req("GET", self._url(name), accept="application/vnd.github.raw")
        if status == 404:
            return None
        if status != 200:
            self._fail("read", status, body)
        return body

    def put(self, name, data, message=""):
        body = {"message": message or f"Update {name}",
                "content": base64.b64encode(data).decode()}
        sha = self._sha(name)
        if sha:
            body["sha"] = sha
        if self.branch:
            body["branch"] = self.branch
        status, resp = self._req("PUT", self._url(name).split("?")[0], body)
        if status not in (200, 201):
            self._fail("save", status, resp)

    def delete(self, name, message=""):
        sha = self._sha(name)
        if not sha:
            return
        body = {"message": message or f"Remove {name}", "sha": sha}
        if self.branch:
            body["branch"] = self.branch
        status, resp = self._req("DELETE", self._url(name).split("?")[0], body)
        if status not in (200, 204):
            self._fail("delete", status, resp)

    def where(self):
        return f"the private GitHub repo {self.repo}"


def get_store():
    repo = (os.environ.get("DATA_REPO") or "").strip()
    token = (os.environ.get("GITHUB_TOKEN") or "").strip()
    if repo and token:
        return GitHubStore(repo, token, branch=os.environ.get("DATA_BRANCH") or None)
    return DiskStore(os.environ.get("DATA_DIR") or os.path.join(BASE, "data"))
