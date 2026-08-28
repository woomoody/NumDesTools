from wtbg.search import search_pexels


class _SearchResp:
    def raise_for_status(self):
        pass

    def json(self):
        return {
            "photos": [
                {
                    "id": 123,
                    "alt": "bad crowded city",
                    "src": {"original": "https://images.pexels.com/photos/123/p.jpeg"},
                },
                {
                    "id": 456,
                    "alt": "quiet forest",
                    "src": {"original": "https://images.pexels.com/photos/456/q.jpeg"},
                },
            ]
        }


class _DownloadResp:
    def raise_for_status(self):
        pass

    content = b"IMGDATA"


def test_search_pexels_downloads_photos(monkeypatch, tmp_path):
    calls = []

    def fake_get(url, params=None, headers=None, timeout=None):
        calls.append({"url": url, "params": params, "headers": headers})
        if "api.pexels.com" in url:
            return _SearchResp()
        return _DownloadResp()

    monkeypatch.setattr("wtbg.search.requests.get", fake_get)
    fns = search_pexels("dark starfield", 2, str(tmp_path), "sk-pex")

    assert set(fns) == {"pexels-photo-123.jpeg", "pexels-photo-456.jpeg"}
    assert (tmp_path / "pexels-photo-123.jpeg").read_bytes() == b"IMGDATA"
    # search call carried query + auth
    assert calls[0]["params"]["query"] == "dark starfield"
    assert calls[0]["headers"]["Authorization"] == "sk-pex"
    # download call hit the image URL
    assert "images.pexels.com" in calls[1]["url"]


def test_search_pexels_skips_already_downloaded(monkeypatch, tmp_path):
    (tmp_path / "pexels-photo-123.jpeg").write_bytes(b"OLD")

    def fake_get(url, params=None, headers=None, timeout=None):
        if "api.pexels.com" in url:
            return _SearchResp()
        return _DownloadResp()

    monkeypatch.setattr("wtbg.search.requests.get", fake_get)
    fns = search_pexels("nebula", 2, str(tmp_path), "sk-pex")
    # 123 already exists → kept (not re-downloaded), 456 downloaded
    assert "pexels-photo-123.jpeg" in fns
    assert "pexels-photo-456.jpeg" in fns
    assert (
        tmp_path / "pexels-photo-123.jpeg"
    ).read_bytes() == b"OLD"  # not overwritten


def test_search_pexels_adds_negative_constraints_and_filters_results(
    monkeypatch, tmp_path
):
    calls = []

    def fake_get(url, params=None, headers=None, timeout=None):
        calls.append({"url": url, "params": params, "headers": headers})
        if "api.pexels.com" in url:
            return _SearchResp()
        return _DownloadResp()

    monkeypatch.setattr("wtbg.search.requests.get", fake_get)

    fns = search_pexels(
        "forest",
        2,
        str(tmp_path),
        "sk-pex",
        negative_keywords=["bad", "crowded"],
    )

    assert fns == ["pexels-photo-456.jpeg"]
    query = calls[0]["params"]["query"]
    assert "forest" in query
    assert "-bad" in query
    assert "-crowded" in query


def test_search_pexels_propagates_requested_page(monkeypatch, tmp_path):
    calls = []

    def fake_get(url, params=None, headers=None, timeout=None):
        calls.append({"url": url, "params": params, "headers": headers})
        return _SearchResp() if "api.pexels.com" in url else _DownloadResp()

    monkeypatch.setattr("wtbg.search.requests.get", fake_get)

    search_pexels("dark starfield", 1, str(tmp_path), "sk-pex", page=7)

    assert calls[0]["params"]["page"] == 7
