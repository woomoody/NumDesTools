import base64
import json
import subprocess
from pathlib import Path

import pytest

from wtbg.generator import generate_image


class _FakeResp:
    def __init__(self, payload):
        self._payload = payload

    def raise_for_status(self):
        pass

    def json(self):
        return self._payload


_PNG_BYTES = base64.b64decode(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII="
)


def _reject_litellm(*args, **kwargs):
    pytest.fail("LiteLLM must not run when lazycreat succeeds")


def test_generate_image_builds_lazycreat_request(monkeypatch, tmp_path):
    captured = {}

    def fake_run(command, **kwargs):
        captured["command"] = command
        captured["kwargs"] = kwargs
        request_path = Path(command[-1])
        request = json.loads(request_path.read_text(encoding="utf-8"))
        captured["request"] = request
        output = Path(request["output_dir"]) / "image" / "2026-08-24" / "run"
        output.mkdir(parents=True)
        (output / "image-01.png").write_bytes(_PNG_BYTES)
        return subprocess.CompletedProcess(command, 0, b"", b"")

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", _reject_litellm)

    generate_image(
        "a dark starfield", str(tmp_path), "sk-test", "https://gw", "gpt-image-2"
    )

    assert captured["command"] == [
        "uv",
        "run",
        "--project",
        r"C:\Pro\ExcelToolsAlbum\ExcelDna-Pro\NumDesTools\tools\lazycreat",
        "python",
        "-m",
        "lazycreat.backend",
        "--request",
        captured["command"][-1],
    ]
    assert captured["kwargs"]["timeout"] > 0
    assert captured["kwargs"]["capture_output"] is True
    assert captured["kwargs"]["check"] is True
    assert captured["request"] == {
        "version": 1,
        "kind": "image",
        "prompt": "a dark starfield",
        "reference_images": [],
        "parameters": {"size": "2K Landscape"},
        "count": 1,
        "output_dir": captured["request"]["output_dir"],
    }


def test_generate_image_passes_explicit_lazycreat_model(monkeypatch, tmp_path):
    captured = {}

    def fake_run(command, **kwargs):
        request_path = Path(command[-1])
        request = json.loads(request_path.read_text(encoding="utf-8"))
        captured["request"] = request
        output = Path(request["output_dir"]) / "image"
        output.mkdir(parents=True)
        (output / "image-01.png").write_bytes(_PNG_BYTES)
        return subprocess.CompletedProcess(command, 0, b"", b"")

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", _reject_litellm)

    generate_image(
        "a dark starfield",
        str(tmp_path),
        model="gpt-image-2",
        lazycreat_model="website-image-model",
    )

    assert captured["request"]["model"] == "website-image-model"


def test_generate_image_preserves_explicit_size_for_both_paths(monkeypatch, tmp_path):
    captured = {}

    def fake_run(command, **kwargs):
        request_path = Path(command[-1])
        request = json.loads(request_path.read_text(encoding="utf-8"))
        captured["request"] = request
        output = Path(request["output_dir"]) / "image"
        output.mkdir(parents=True)
        (output / "image-01.png").write_bytes(_PNG_BYTES)
        return subprocess.CompletedProcess(command, 0, b"", b"")

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", _reject_litellm)

    generate_image("a dark starfield", str(tmp_path), size="640x480")

    assert captured["request"]["parameters"] == {"size": "640x480"}


def test_generate_image_copies_lazycreat_png_to_flat_destination(monkeypatch, tmp_path):
    captured = {}

    def fake_run(command, **kwargs):
        request_path = Path(command[-1])
        request = json.loads(request_path.read_text(encoding="utf-8"))
        output = Path(request["output_dir"]) / "image" / "date" / "run"
        output.mkdir(parents=True)
        source = output / "image-01.png"
        source.write_bytes(_PNG_BYTES)
        captured["request_path"] = request_path
        captured["source"] = source
        return subprocess.CompletedProcess(command, 0, b"", b"")

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", _reject_litellm)

    name = generate_image("a dark starfield", str(tmp_path))

    destination = tmp_path / name
    assert name.startswith("lazycreat-") and name.endswith(".png")
    assert destination.read_bytes() == _PNG_BYTES
    assert destination.parent == tmp_path
    assert captured["source"].exists() is False
    assert captured["request_path"].exists() is False


def test_generate_image_falls_back_to_litellm_on_lazycreat_failure(
    monkeypatch, tmp_path, capsys
):
    command_seen = []

    def fake_run(command, **kwargs):
        command_seen.append((command, kwargs))
        raise subprocess.TimeoutExpired(command, kwargs["timeout"])

    captured = {}
    b64 = base64.b64encode(b"PNGDATA").decode()

    def fake_post(url, json=None, headers=None, timeout=None):
        captured["url"] = url
        captured["json"] = json
        captured["headers"] = headers
        captured["timeout"] = timeout
        return _FakeResp({"data": [{"b64_json": b64}]})

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)

    name = generate_image("a dark starfield", str(tmp_path), "sk-test", "https://gw")

    assert command_seen
    assert (tmp_path / name).read_bytes() == b"PNGDATA"
    assert captured["url"] == "https://gw/images/generations"
    assert captured["json"] == {
        "model": "gpt-image-2",
        "prompt": "a dark starfield",
        "n": 1,
        "size": "2304x1728",
    }
    assert captured["headers"] == {"Authorization": "Bearer sk-test"}
    assert captured["timeout"] == 300
    assert "lazycreat fallback" in capsys.readouterr().err


def test_generate_image_propagates_lazycreat_download_failure(monkeypatch, tmp_path):
    def fake_run(command, **kwargs):
        raise subprocess.CalledProcessError(3, command, stderr=b"download failed")

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", _reject_litellm)

    with pytest.raises(RuntimeError, match="download failed"):
        generate_image("a dark starfield", str(tmp_path))


def test_generate_image_litellm_name_has_source_prefix(monkeypatch, tmp_path):
    b64 = base64.b64encode(b"PNGDATA").decode()
    monkeypatch.setattr(
        subprocess,
        "run",
        lambda *args, **kwargs: (_ for _ in ()).throw(
            subprocess.TimeoutExpired(args[0], kwargs["timeout"])
        ),
    )
    monkeypatch.setattr(
        "wtbg.generator.requests.post",
        lambda *args, **kwargs: _FakeResp({"data": [{"b64_json": b64}]}),
    )

    assert generate_image("a dark starfield", str(tmp_path), "sk-test").startswith(
        "litellm-"
    )


def test_generate_image_diagnostics_redact_secrets_from_lazycreat_output(
    monkeypatch, tmp_path, capsys
):
    b64 = base64.b64encode(b"PNGDATA").decode()

    def fake_run(command, **kwargs):
        raise subprocess.CalledProcessError(
            17,
            command,
            output="browser started",
            stderr="browser auth failed with sk-super-secret",
        )

    def fake_post(url, json=None, headers=None, timeout=None):
        return _FakeResp({"data": [{"b64_json": b64}]})

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)

    generate_image("a dark starfield", str(tmp_path), "sk-test")

    error = capsys.readouterr().err
    assert "exit=17" in error
    assert "browser started" in error
    assert "browser auth failed" in error
    assert "sk-super-secret" not in error


def test_generate_image_cleans_lazycreat_temp_files_on_fallback(monkeypatch, tmp_path):
    captured = {}
    b64 = base64.b64encode(b"PNGDATA").decode()

    def fake_run(command, **kwargs):
        request_path = Path(command[-1])
        request = json.loads(request_path.read_text(encoding="utf-8"))
        output = Path(request["output_dir"]) / "image" / "date" / "run"
        output.mkdir(parents=True)
        (output / "image-01.png").write_bytes(_PNG_BYTES)
        captured["request_path"] = request_path
        captured["output_dir"] = Path(request["output_dir"])
        raise subprocess.CalledProcessError(1, command, stderr=b"browser auth failed")

    def fake_post(url, json=None, headers=None, timeout=None):
        return _FakeResp({"data": [{"b64_json": b64}]})

    monkeypatch.setattr(subprocess, "run", fake_run)
    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)

    generate_image("a dark starfield", str(tmp_path), "sk-test")

    assert captured["request_path"].exists() is False
    assert captured["output_dir"].exists() is False


def test_generate_image_decodes_b64_to_png_file(monkeypatch, tmp_path):
    b64 = base64.b64encode(b"PNGDATA").decode()
    captured = {}

    def fake_post(url, json=None, headers=None, timeout=None):
        captured["url"] = url
        captured["json"] = json
        captured["headers"] = headers
        return _FakeResp({"data": [{"b64_json": b64}]})

    monkeypatch.setattr(
        subprocess,
        "run",
        lambda *args, **kwargs: (_ for _ in ()).throw(
            subprocess.CalledProcessError(1, args[0])
        ),
    )
    monkeypatch.setattr("wtbg.generator.requests.post", fake_post)
    fn = generate_image("a dark starfield", str(tmp_path), "sk-test", "https://gw")
    assert fn.endswith(".png")
    assert (tmp_path / fn).read_bytes() == b"PNGDATA"
    assert captured["url"] == "https://gw/images/generations"
    assert captured["json"]["model"] == "gpt-image-2"
    assert captured["json"]["prompt"] == "a dark starfield"
    assert captured["headers"]["Authorization"] == "Bearer sk-test"
