from wtbg.library import scan_library, url_to_filename, download_image


def test_scan_library_lists_image_files_only(tmp_path):
    (tmp_path / "a.png").write_bytes(b"")
    (tmp_path / "b.jpg").write_bytes(b"")
    (tmp_path / "c.jpeg").write_bytes(b"")
    (tmp_path / "ignore.txt").write_bytes(b"")
    (tmp_path / "ignore.md").write_bytes(b"")
    found = scan_library(str(tmp_path))
    assert sorted(found) == ["a.png", "b.jpg", "c.jpeg"]


def test_scan_library_empty_dir_returns_empty(tmp_path):
    assert scan_library(str(tmp_path)) == []


def test_url_to_filename_uses_basename():
    assert (
        url_to_filename(
            "https://images.pexels.com/photos/14532688/pexels-photo-14532688.png"
        )
        == "pexels-photo-14532688.png"
    )


def test_url_to_filename_strips_query_string():
    assert url_to_filename("https://x.com/a/b.jpg?w=100&h=200") == "b.jpg"


class _FakeResp:
    def __init__(self, content):
        self.content = content

    def raise_for_status(self):
        pass


def test_download_image_writes_file_under_basename(monkeypatch, tmp_path):
    monkeypatch.setattr(
        "wtbg.library.requests.get",
        lambda url, timeout=60: _FakeResp(b"IMGDATA"),
    )
    fn = download_image("https://x.com/pics/photo-123.png", str(tmp_path))
    assert fn == "photo-123.png"
    assert (tmp_path / "photo-123.png").read_bytes() == b"IMGDATA"
