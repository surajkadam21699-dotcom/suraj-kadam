import json
from pathlib import Path

import pytest

import upload

CONFIG = json.loads(Path(upload.__file__).with_name("config.json").read_text())
ROW = {"title": "T <b>", "caption": "C", "hashtags": "#a #b"}


def test_parse_captions_skips_headers_and_handles_escaped_pipes():
    text = (
        "# Titles\n\n| File | Title | Caption | Hashtags |\n|---|---|---|---|\n"
        "| a_facts.mp4 | One \\| Two | Hello | #x #y |\n"
    )
    assert upload.parse_captions(text) == {
        "a_facts.mp4": {"title": "One | Two", "caption": "Hello", "hashtags": "#x #y"}
    }


def test_only_kids_videos_are_marked_made_for_kids():
    kids = upload.youtube_body("kids-fruits_facts.mp4", ROW, CONFIG)
    epic = upload.youtube_body("ramayana-hanuman_facts.mp4", ROW, CONFIG)
    assert kids["status"]["selfDeclaredMadeForKids"] is True
    assert "selfDeclaredMadeForKids" not in epic["status"]
    assert epic["snippet"]["title"] == "T b"


@pytest.mark.parametrize(
    "error, status, tried_again",
    [
        (None, "done", False),
        (upload.NotPosted("no"), "failed", True),
        (ConnectionError("lost"), "started", False),
    ],
)
def test_a_video_that_may_be_public_is_never_posted_again(error, status, tried_again):
    state, saved = {}, []

    def action():
        assert saved[-1]["v.mp4"]["youtube"]["status"] == "started"
        if error:
            raise error
        return "link"

    def save(value):
        saved.append(json.loads(json.dumps(value)))

    assert upload.post("youtube", action, "v.mp4", state, save) is (error is None)
    assert saved[-1]["v.mp4"]["youtube"]["status"] == status
    assert ("youtube" in upload.platforms_to_do(state["v.mp4"], CONFIG)) is tried_again


def test_gives_up_after_max_attempts():
    entry = {"youtube": {"status": "failed", "attempts": 3}, "instagram": {"status": "done"}}
    assert upload.platforms_to_do(entry, CONFIG) == []


def test_instagram_stays_open_when_only_youtube_is_set_up():
    assert upload.platforms_to_do({}, CONFIG, ["youtube"]) == ["youtube"]
    assert upload.platforms_to_do({"youtube": {"status": "done"}}, CONFIG) == ["instagram"]


@pytest.mark.parametrize("token", ["", "4/0Axyz", "ya29.xyz", "GOCSPX-xyz", "xyz", '"1//xyz"', "1//xyz abc"])
def test_wrong_google_value_is_named_without_showing_it(token):
    with pytest.raises(upload.NotPosted) as caught:
        upload.check_refresh_token(token)
    assert "xyz" not in str(caught.value)


def test_refresh_token_with_the_right_form_is_accepted():
    upload.check_refresh_token("1//0gAbc-_def")


def test_errors_do_not_contain_tokens():
    class Response:
        ok, status_code, content = False, 400, b"x"
        url = "https://example.com/?access_token=secret"

        def json(self):
            return {"error": {"message": "Bad request"}}

    with pytest.raises(upload.NotPosted) as caught:
        upload.check(Response(), "Step")
    assert str(caught.value) == "Step: HTTP 400 Bad request"
