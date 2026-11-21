import json

from isda_pptgen.build_ws import get_bible_verses


class _FakeResponse:
    def __init__(self, payload: dict):
        self._payload = json.dumps(payload).encode()

    def __enter__(self):
        return self

    def __exit__(self, *args):
        return False

    def read(self):
        return self._payload


def test_get_bible_verses_collapses_internal_newlines(monkeypatch):
    """bible-api.com embeds newlines in verse text (e.g. Psalms); they must
    not leak into the slide as random line breaks."""
    payload = {
        "verses": [
            {"verse": 1, "text": "The LORD\nis my shepherd; I shall not want."},
            {"verse": 2, "text": "He maketh me to lie down in green pastures."},
        ]
    }

    def fake_urlopen(req, **kwargs):
        return _FakeResponse(payload)

    monkeypatch.setattr("urllib.request.urlopen", fake_urlopen)

    assert get_bible_verses("Psalm 23") == (
        ("1", "The LORD is my shepherd; I shall not want."),
        ("2", "He maketh me to lie down in green pastures."),
    )


def test_get_bible_verses_empty_reference():
    assert get_bible_verses("") == (("1", "No reference provided."),)


def test_get_bible_verses_network_error(monkeypatch):
    def fake_urlopen(req, **kwargs):
        raise OSError("connection refused")

    monkeypatch.setattr("urllib.request.urlopen", fake_urlopen)

    assert get_bible_verses("Psalm 23") == (("?", "Error fetching scripture."),)
