from wtbg.wt_settings import set_background_image, apply_background_to_file
import json


def test_set_background_image_updates_defaults_path():
    settings = {"profiles": {"defaults": {"backgroundImage": "old.png"}}}
    result = set_background_image(settings, "C:/imgs/new.png")
    assert result["profiles"]["defaults"]["backgroundImage"] == "C:/imgs/new.png"


def test_apply_background_to_file_preserves_other_keys(tmp_path):
    p = tmp_path / "settings.json"
    original = {
        "$schema": "x",
        "profiles": {
            "defaults": {"backgroundImage": "old.png", "colorScheme": "OneDarkPro"},
            "list": [{"name": "a"}],
        },
    }
    p.write_text(json.dumps(original), encoding="utf-8")
    apply_background_to_file(str(p), "C:/imgs/new.png")
    d = json.loads(p.read_text(encoding="utf-8"))
    assert d["profiles"]["defaults"]["backgroundImage"] == "C:/imgs/new.png"
    assert d["profiles"]["defaults"]["colorScheme"] == "OneDarkPro"
    assert d["profiles"]["list"][0]["name"] == "a"
    assert d["$schema"] == "x"
