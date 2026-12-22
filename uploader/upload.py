"""Post videos from a Google Drive folder to YouTube and Instagram.

A video is posted only when it is in the "Ready to post" folder. Each video goes
to each platform once: progress is saved on the `uploader-state` branch before
an upload starts, so a crash can never cause a second post.
"""

import argparse
import base64
import json
import os
import re
import sys
import tempfile
import time
from pathlib import Path

import requests

DRIVE = "https://www.googleapis.com/drive/v3"
YOUTUBE = "https://www.googleapis.com/youtube/v3"
YOUTUBE_UPLOAD = "https://www.googleapis.com/upload/youtube/v3/videos"
INSTAGRAM = "https://graph.instagram.com/v24.0"
GITHUB = "https://api.github.com"
STATE_BRANCH = "uploader-state"
STATE_FILE = "posted.json"
HANDOFF_TAG = "video-handoff"
TIMEOUT = 60


class NotPosted(Exception):
    """The upload failed and nothing went public, so trying again is safe."""


def check(response, what):
    """Return the response's JSON, or raise without exposing URLs or tokens."""
    if response.ok:
        return response.json() if response.content else {}
    try:
        error = response.json().get("error", {})
        detail = error.get("message", "") if isinstance(error, dict) else str(error)
    except (ValueError, AttributeError):
        detail = ""
    raise NotPosted(f"{what}: HTTP {response.status_code} {detail}".strip())


# --- captions ---------------------------------------------------------------


def parse_captions(text):
    """Read `| file | title | caption | hashtags |` rows into a dict by file name."""
    rows = {}
    for line in text.splitlines():
        if not line.strip().startswith("|"):
            continue
        cells = re.split(r"(?<!\\)\|", line.strip().strip("|"))
        cells = [c.replace("\\|", "|").strip() for c in cells]
        if len(cells) >= 4 and cells[0].lower().endswith((".mp4", ".mov")):
            rows[cells[0]] = {"title": cells[1], "caption": cells[2], "hashtags": cells[3]}
    return rows


def youtube_body(name, row, config):
    title = re.sub(r"[<>]", "", row["title"])[:100]
    description = re.sub(r"[<>]", "", f"{row['caption']}\n\n{row['hashtags']}")
    status = {"privacyStatus": config["youtube_privacy"]}
    if name.startswith(config["made_for_kids_prefix"]):
        status["selfDeclaredMadeForKids"] = True
    return {
        "snippet": {
            "title": title,
            "description": description,
            "categoryId": config["youtube_category_id"],
        },
        "status": status,
    }


def instagram_caption(row):
    return f"{row['title']}\n\n{row['caption']}\n\n{row['hashtags']}"[:2200]


# --- Google -----------------------------------------------------------------


def secret(name):
    """Read a secret, ignoring spaces or line breaks picked up when it was pasted."""
    return os.environ.get(name, "").strip()


def check_refresh_token(token):
    """Name the usual mix-ups on the OAuth Playground page, without showing the value."""
    if not token:
        raise NotPosted("GOOGLE_REFRESH_TOKEN is missing")
    if token.startswith("4/"):
        raise NotPosted("GOOGLE_REFRESH_TOKEN holds the authorization code, not the refresh token")
    if token.startswith("ya29."):
        raise NotPosted("GOOGLE_REFRESH_TOKEN holds the access token, not the refresh token")
    if token.startswith("GOCSPX-"):
        raise NotPosted("GOOGLE_REFRESH_TOKEN holds the client secret, not the refresh token")
    if token.endswith(".apps.googleusercontent.com"):
        raise NotPosted("GOOGLE_REFRESH_TOKEN holds the client ID, not the refresh token")
    if not token.startswith("1//") or re.search(r"[\s\"'{},:]", token):
        raise NotPosted(
            "GOOGLE_REFRESH_TOKEN does not look like a refresh token. It should start with 1// "
            "and have no spaces, quotes or other text around it"
        )


def google_session():
    check_refresh_token(secret("GOOGLE_REFRESH_TOKEN"))
    response = requests.post(
        "https://oauth2.googleapis.com/token",
        data={
            "client_id": secret("GOOGLE_CLIENT_ID"),
            "client_secret": secret("GOOGLE_CLIENT_SECRET"),
            "refresh_token": secret("GOOGLE_REFRESH_TOKEN"),
            "grant_type": "refresh_token",
        },
        timeout=TIMEOUT,
    )
    if response.status_code == 400 and "invalid_grant" in response.text:
        raise NotPosted(
            "GOOGLE_REFRESH_TOKEN has the right form, but Google rejected it. Create a new one with the same client ID and "
            "secret that are saved here, and copy the whole value."
        )
    session = requests.Session()
    token = check(response, "Google sign-in")["access_token"]
    session.headers["Authorization"] = f"Bearer {token}"
    return session


def drive_list(google, query, order="createdTime"):
    files, page = [], None
    while True:
        params = {
            "q": f"{query} and trashed = false",
            "fields": "nextPageToken,files(id,name,size,createdTime)",
            "orderBy": order,
            "pageSize": 200,
        }
        if page:
            params["pageToken"] = page
        data = check(google.get(f"{DRIVE}/files", params=params, timeout=TIMEOUT), "Drive list")
        files += data["files"]
        page = data.get("nextPageToken")
        if not page:
            return files


def find_folder(google, name, parent=None):
    query = f"name = '{name}' and mimeType = 'application/vnd.google-apps.folder' and 'me' in owners"
    if parent:
        query += f" and '{parent}' in parents"
    found = drive_list(google, query)
    if len(found) != 1:
        raise NotPosted(f"Expected one Drive folder named '{name}', found {len(found)}")
    return found[0]["id"]


def load_captions(google, parent):
    """Merge captions.md from the main folder and its subfolders. The newest wins."""
    folders = [parent] + [
        f["id"]
        for f in drive_list(
            google, f"'{parent}' in parents and mimeType = 'application/vnd.google-apps.folder'"
        )
    ]
    files = []
    for folder in folders:
        files += drive_list(google, f"name = 'captions.md' and '{folder}' in parents")
    rows = {}
    for item in sorted(files, key=lambda f: f["createdTime"]):
        response = google.get(f"{DRIVE}/files/{item['id']}", params={"alt": "media"}, timeout=TIMEOUT)
        if not response.ok:
            check(response, "Drive captions")
        rows.update(parse_captions(response.content.decode("utf-8")))
    return rows


def download(google, item, folder):
    path = Path(folder) / "video.mp4"
    with google.get(
        f"{DRIVE}/files/{item['id']}", params={"alt": "media"}, stream=True, timeout=TIMEOUT
    ) as response:
        if not response.ok:
            check(response, "Drive download")
        with path.open("wb") as out:
            for chunk in response.iter_content(1 << 20):
                out.write(chunk)
    if path.stat().st_size != int(item["size"]):
        raise NotPosted("Drive download is incomplete")
    return path


def check_youtube_channel(google, config):
    data = check(
        google.get(f"{YOUTUBE}/channels", params={"part": "id", "mine": "true"}, timeout=TIMEOUT),
        "YouTube channel",
    )
    if config["youtube_channel_id"] not in [c["id"] for c in data.get("items", [])]:
        raise NotPosted("The Google sign-in is for a different YouTube channel than config.json")


def post_youtube(google, path, name, row, config):
    size = path.stat().st_size
    start = google.post(
        YOUTUBE_UPLOAD,
        params={"uploadType": "resumable", "part": "snippet,status"},
        headers={"X-Upload-Content-Type": "video/mp4", "X-Upload-Content-Length": str(size)},
        json=youtube_body(name, row, config),
        timeout=TIMEOUT,
    )
    if not start.ok:
        check(start, "YouTube upload start")
    with path.open("rb") as video:
        done = google.put(
            start.headers["Location"],
            data=video,
            headers={"Content-Type": "video/mp4", "Content-Length": str(size)},
            timeout=600,
        )
    if done.status_code >= 500:
        raise RuntimeError(f"YouTube upload ended with HTTP {done.status_code}")
    return f"https://www.youtube.com/watch?v={check(done, 'YouTube upload')['id']}"


# --- GitHub (progress file and short-lived public video link) ---------------


class GitHub:
    def __init__(self):
        self.repo = f"{GITHUB}/repos/{os.environ['GITHUB_REPOSITORY']}"
        self.http = requests.Session()
        self.http.headers.update(
            {
                "Authorization": f"Bearer {os.environ['GITHUB_TOKEN']}",
                "Accept": "application/vnd.github+json",
            }
        )
        self.sha = None

    def load_state(self):
        url = f"{self.repo}/contents/{STATE_FILE}"
        response = self.http.get(url, params={"ref": STATE_BRANCH}, timeout=TIMEOUT)
        if response.status_code == 404:
            return {}
        data = check(response, "GitHub progress file")
        self.sha = data["sha"]
        return json.loads(base64.b64decode(data["content"]))

    def ensure_branch(self):
        response = self.http.get(f"{self.repo}/git/ref/heads/{STATE_BRANCH}", timeout=TIMEOUT)
        if response.status_code != 404:
            check(response, "GitHub progress branch")
            return
        created = self.http.post(
            f"{self.repo}/git/refs",
            json={"ref": f"refs/heads/{STATE_BRANCH}", "sha": os.environ["GITHUB_SHA"]},
            timeout=TIMEOUT,
        )
        check(created, "GitHub progress branch")

    def save_state(self, state):
        if self.sha is None:
            self.ensure_branch()
        text = json.dumps(state, indent=2, ensure_ascii=False, sort_keys=True) + "\n"
        body = {
            "message": "Update posted videos",
            "content": base64.b64encode(text.encode()).decode(),
            "branch": STATE_BRANCH,
        }
        if self.sha:
            body["sha"] = self.sha
        response = self.http.put(f"{self.repo}/contents/{STATE_FILE}", json=body, timeout=TIMEOUT)
        self.sha = check(response, "GitHub progress file")["content"]["sha"]

    def publish_temporarily(self, path):
        """Instagram fetches videos from a public link, so host the file briefly."""
        response = self.http.get(f"{self.repo}/releases/tags/{HANDOFF_TAG}", timeout=TIMEOUT)
        if response.status_code == 404:
            response = self.http.post(
                f"{self.repo}/releases",
                json={
                    "tag_name": HANDOFF_TAG,
                    "name": "Video handoff (temporary files)",
                    "prerelease": True,
                },
                timeout=TIMEOUT,
            )
        release = check(response, "GitHub release")
        with path.open("rb") as video:
            asset = self.http.post(
                release["upload_url"].split("{")[0],
                params={"name": f"video-{int(time.time())}.mp4"},
                headers={"Content-Type": "video/mp4"},
                data=video,
                timeout=600,
            )
        return check(asset, "GitHub video link")

    def remove_temporary(self, asset):
        self.http.delete(f"{self.repo}/releases/assets/{asset['id']}", timeout=TIMEOUT)


# --- Instagram --------------------------------------------------------------


def instagram_account(config):
    session = requests.Session()
    session.headers["Authorization"] = f"Bearer {secret('INSTAGRAM_TOKEN')}"
    me = check(
        session.get(f"{INSTAGRAM}/me", params={"fields": "user_id,username"}, timeout=TIMEOUT),
        "Instagram sign-in",
    )
    if me.get("username") != config["instagram_username"]:
        raise NotPosted("The Instagram token is for a different account than config.json")
    return session, me["user_id"]


def post_instagram(account, github, path, row):
    session, user_id = account
    asset = github.publish_temporarily(path)
    try:
        container = check(
            session.post(
                f"{INSTAGRAM}/{user_id}/media",
                data={
                    "media_type": "REELS",
                    "video_url": asset["browser_download_url"],
                    "caption": instagram_caption(row),
                },
                timeout=TIMEOUT,
            ),
            "Instagram upload",
        )["id"]
        for _ in range(30):
            status = check(
                session.get(f"{INSTAGRAM}/{container}", params={"fields": "status_code,status"}, timeout=TIMEOUT),
                "Instagram processing",
            )
            if status["status_code"] == "FINISHED":
                break
            if status["status_code"] in ("ERROR", "EXPIRED"):
                raise NotPosted(f"Instagram could not process the video: {status.get('status', '')}")
            time.sleep(10)
        else:
            raise NotPosted("Instagram took too long to process the video")
    except requests.RequestException as error:
        raise NotPosted(f"Instagram upload lost its connection ({type(error).__name__})") from None
    finally:
        github.remove_temporary(asset)

    response = session.post(
        f"{INSTAGRAM}/{user_id}/media_publish", data={"creation_id": container}, timeout=TIMEOUT
    )
    if response.status_code >= 500:
        raise RuntimeError(f"Instagram publish ended with HTTP {response.status_code}")
    media = check(response, "Instagram publish")["id"]
    link = session.get(f"{INSTAGRAM}/{media}", params={"fields": "permalink"}, timeout=TIMEOUT)
    return link.json().get("permalink", media) if link.ok else media


# --- main -------------------------------------------------------------------


def platforms_to_do(entry, config, platforms=("youtube", "instagram")):
    """Skip a platform that is done, may already be public, or failed too often."""
    todo = []
    for platform in platforms:
        record = entry.get(platform, {})
        status = record.get("status")
        if status is None or (status == "failed" and record["attempts"] < config["max_attempts"]):
            todo.append(platform)
    return todo


def post(platform, action, name, state, save):
    """Run one upload, saving progress before and after. Returns True on success."""
    record = state.setdefault(name, {}).setdefault(platform, {"attempts": 0})
    record["attempts"] += 1
    record["status"] = "started"
    save(state)
    try:
        record["url"] = action()
        record["status"] = "done"
        print(f"{platform}: posted {name} {record['url']}")
    except NotPosted as error:
        record["status"] = "failed"
        print(f"::error::{platform}: {name} was not posted. {error}")
    except Exception as error:  # may be public already: keep "started" so it is never repeated
        print(
            f"::error::{platform}: {name} may or may not be posted ({type(error).__name__}). "
            "Check the account. It will not be tried again."
        )
    save(state)
    return record["status"] == "done"


def run(config, check_only=False):
    google = google_session()
    check_youtube_channel(google, config)
    print("YouTube: signed in to the right channel.")
    platforms, account = ["youtube"], None
    if secret("INSTAGRAM_TOKEN"):
        account = instagram_account(config)
        platforms.append("instagram")
        print("Instagram: signed in to the right account.")
    else:
        print("Instagram: not set up yet, so this run covers YouTube only.")
    parent = find_folder(google, config["parent_folder"])
    ready = find_folder(google, config["ready_folder"], parent)
    captions = load_captions(google, parent)
    videos = drive_list(google, f"'{ready}' in parents and mimeType contains 'video/'")
    github = GitHub()
    state = github.load_state()
    print(f"Drive: {len(videos)} video(s) in '{config['ready_folder']}'.")

    ok, handled = True, 0
    for item in videos:
        name = item["name"]
        todo = platforms_to_do(state.get(name, {}), config, platforms)
        if name in config["never_post"] or not todo:
            continue
        if name not in captions:
            print(f"::error::{name} has no row in captions.md, so it was not posted.")
            ok = False
            continue
        if handled >= config["max_videos_per_run"]:
            break
        handled += 1
        if check_only:
            print(f"Would post {name} to {', '.join(todo)}: {captions[name]['title']}")
            continue
        with tempfile.TemporaryDirectory() as folder:
            path = download(google, item, folder)
            actions = {
                "youtube": lambda: post_youtube(google, path, name, captions[name], config),
                "instagram": lambda: post_instagram(account, github, path, captions[name]),
            }
            for platform in todo:
                ok = post(platform, actions[platform], name, state, github.save_state) and ok
    if not handled:
        print("Nothing new to post.")
    return ok


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--check", action="store_true", help="test the setup without posting")
    args = parser.parse_args()
    config = json.loads(Path(__file__).with_name("config.json").read_text(encoding="utf-8"))
    try:
        return 0 if run(config, args.check) else 1
    except NotPosted as error:
        print(f"::error::{error}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
