import hashlib
import importlib.util
import json
import os
import subprocess
import sys
from pathlib import Path

import pytest
from PIL import Image, ImageFont


SCRIPT = Path(__file__).resolve().parents[1] / "scripts" / "render_indication.py"
SPEC = importlib.util.spec_from_file_location("render_indication", SCRIPT)
assert SPEC is not None and SPEC.loader is not None
renderer = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(renderer)


def digest(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def save_group(path, group):
    path.write_text(json.dumps(group, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def fixture_group(tmp_path, mode="RGB", size=(700, 460)):
    source_dir = tmp_path / "source"
    source_dir.mkdir()
    source_path = source_dir / "original.png"
    image = Image.new(mode, size)
    pixels = [
        ((x % 256, y % 256, (x + y) % 256, (x * 3 + y) % 256)
         if mode == "RGBA" else (x % 256, y % 256, (x + y) % 256))
        for y in range(size[1]) for x in range(size[0])
    ]
    image.putdata(pixels)
    image.save(source_path, icc_profile=b"test-profile-preservation")
    work = tmp_path / "work"
    work.mkdir()
    group_path = work / "G01.json"
    group = {
        "group_id": "G01",
        "source_path": "../source/original.png",
        "annotations": [
            {"id": 1, "start": [100, 100], "end": [260, 160],
             "feature": "First visible feature", "visible_basis": "Visible boundary"},
            {"id": 2, "start": [540, 310], "end": [390, 210],
             "feature": "Second visible feature", "visible_basis": "Visible texture",
             "limitation": "Synthetic fixture only"},
        ],
    }
    save_group(group_path, group)
    return group_path, source_path, group


@pytest.mark.parametrize("mode", ["RGB", "RGBA"])
def test_saved_pixels_recompose_preserve_source_and_repeat_identically(tmp_path, mode):
    group_path, source_path, _ = fixture_group(tmp_path, mode)
    original = source_path.read_bytes()
    renderer.render(group_path)
    group_bytes = group_path.read_bytes()
    group = json.loads(group_bytes)
    paths = {key: Path(group[key]) for key in ("output_image", "overlay_mask", "preview_350")}
    for path in paths.values():
        assert path.is_relative_to(group_path.parent)
    with Image.open(source_path) as opened:
        source = opened.copy()
    with Image.open(paths["output_image"]) as opened:
        output = opened.copy()
        assert opened.info["icc_profile"] == b"test-profile-preservation"
    with Image.open(paths["overlay_mask"]) as opened:
        overlay = opened.copy()
    with Image.open(paths["preview_350"]) as opened:
        preview = opened.copy()
    assert output.size == source.size == overlay.size
    assert output.mode == mode
    assert overlay.mode == "RGBA"
    assert preview.size == (350, 230)
    reconstructed = Image.alpha_composite(source.convert("RGBA"), overlay).convert(mode)
    assert reconstructed.tobytes() == output.tobytes()
    alpha = overlay.getchannel("A").tobytes()
    band_count = len(source.getbands())
    before, after = source.tobytes(), output.tobytes()
    assert 0 < sum(value > 0 for value in alpha) < source.width * source.height
    assert all(
        before[index * band_count:(index + 1) * band_count]
        == after[index * band_count:(index + 1) * band_count]
        for index, value in enumerate(alpha) if value == 0
    )
    assert source_path.read_bytes() == original
    assert list(source_path.parent.iterdir()) == [source_path]
    metadata = group["renderer"]
    assert metadata["source_file_sha256"] == digest(source_path)
    for key, field in (("output_image", "output_file_sha256"),
                       ("overlay_mask", "overlay_file_sha256"),
                       ("preview_350", "preview_file_sha256")):
        assert metadata[field] == digest(paths[key])
    assert metadata["source_color_mode"] == mode
    assert metadata["source_pixel_sha256"] == hashlib.sha256(before).hexdigest()
    assert metadata["output_pixel_sha256"] == hashlib.sha256(after).hexdigest()
    assert metadata["outside_overlay_pixels_identical"] is True
    assert metadata["overlay_reconstructs_output"] is True
    assert metadata["source_color_profile_preserved"] is True
    artifact_bytes = {key: path.read_bytes() for key, path in paths.items()}
    renderer.render(group_path)
    assert group_path.read_bytes() == group_bytes
    assert {key: path.read_bytes() for key, path in paths.items()} == artifact_bytes


def test_explicit_relative_output_paths_and_cli(tmp_path):
    group_path, _, group = fixture_group(tmp_path)
    group.update(output_image="renders/answer.png", overlay_mask="layers/mask.png", preview_350="review/full.png")
    save_group(group_path, group)
    result = subprocess.run([sys.executable, str(SCRIPT), "--group", str(group_path)],
                            cwd=tmp_path, capture_output=True, text=True)
    assert result.returncode == 0, result.stderr
    summary = json.loads(result.stdout)
    assert Path(summary["output_image"]) == group_path.parent / "renders/answer.png"
    assert Path(summary["overlay_mask"]) == group_path.parent / "layers/mask.png"
    assert Path(summary["preview_350"]) == group_path.parent / "review/full.png"


def test_verification_detects_saved_rgba_rgb_corruption_even_with_zero_alpha(tmp_path, monkeypatch):
    group_path, _, _ = fixture_group(tmp_path, "RGBA")
    original_group = group_path.read_bytes()
    original_write = renderer.write_png

    def corrupt_saved_output(image, path, icc_profile=None):
        if path.name.endswith("_indication.png"):
            image = image.copy()
            assert image.getpixel((0, 0))[3] == 0
            image.putpixel((0, 0), (199, 0, 0, 0))
        original_write(image, path, icc_profile)

    monkeypatch.setattr(renderer, "write_png", corrupt_saved_output)
    with pytest.raises(RuntimeError, match="Pixel preservation"):
        renderer.render(group_path)
    assert group_path.read_bytes() == original_group


@pytest.mark.parametrize("field,value,match", [
    ("id", True, "integers"), ("id", 0, "sequential"), ("id", 2, "sequential"),
    ("start", [True, 10], "numbers"), ("start", [float("nan"), 10], "finite"),
    ("end", [float("inf"), 10], "finite"), ("end", [10 ** 400, 10], "finite"),
    ("end", [700, 10], "outside"), ("end", [10, -1], "outside"),
    ("end", [10, 460], "outside"), ("end", [10, 20, 30], "expected"),
    ("start", [10, 100], "margin"), ("end", [102, 102], "distance"),
    ("feature", " ", "non-empty"), ("visible_basis", None, "non-empty"),
])
def test_invalid_annotation_writes_nothing(tmp_path, field, value, match):
    group_path, source_path, group = fixture_group(tmp_path)
    group["annotations"][0][field] = value
    save_group(group_path, group)
    original_group, original_source = group_path.read_bytes(), source_path.read_bytes()
    with pytest.raises(ValueError, match=match):
        renderer.render(group_path)
    assert list(group_path.parent.iterdir()) == [group_path]
    assert group_path.read_bytes() == original_group
    assert source_path.read_bytes() == original_source


@pytest.mark.parametrize("field", ["output_image", "overlay_mask", "preview_350"])
@pytest.mark.parametrize("target", ["source", "group"])
def test_rejects_direct_and_resolved_protected_aliases(tmp_path, field, target):
    group_path, source_path, group = fixture_group(tmp_path)
    group[field] = "../source/../source/original.png" if target == "source" else "./G01.json"
    save_group(group_path, group)
    original_source = source_path.read_bytes()
    original_group = group_path.read_bytes()
    with pytest.raises(ValueError, match="overwrite"):
        renderer.render(group_path)
    assert source_path.read_bytes() == original_source
    assert group_path.read_bytes() == original_group


@pytest.mark.parametrize("target", ["source", "group", "other-output"])
@pytest.mark.parametrize("link_kind", ["hardlink", "symlink"])
def test_rejects_filesystem_aliases(tmp_path, target, link_kind):
    group_path, source_path, group = fixture_group(tmp_path)
    alias = group_path.parent / "alias.png"
    other_output = group_path.parent / "other.png"
    other_output.write_bytes(b"existing output")
    protected = {"source": source_path, "group": group_path, "other-output": other_output}[target]
    try:
        if link_kind == "hardlink":
            os.link(protected, alias)
        else:
            alias.symlink_to(protected)
    except OSError as error:
        pytest.skip(f"Filesystem does not permit {link_kind}: {error}")
    group["output_image"] = str(alias)
    if target == "other-output":
        group["overlay_mask"] = str(other_output)
    save_group(group_path, group)
    snapshot = {path: path.read_bytes() for path in (source_path, group_path, other_output, alias)}
    with pytest.raises(ValueError, match="alias" if link_kind == "hardlink" else "overwrite|distinct"):
        renderer.render(group_path)
    assert all(path.read_bytes() == value for path, value in snapshot.items())


def test_rejects_duplicate_output_paths_and_bad_output_types(tmp_path):
    group_path, _, group = fixture_group(tmp_path)
    group.update(output_image="same.png", preview_350="./same.png")
    save_group(group_path, group)
    with pytest.raises(ValueError, match="distinct"):
        renderer.render(group_path)
    group.pop("preview_350")
    group["output_image"] = False
    save_group(group_path, group)
    with pytest.raises(ValueError, match="path string"):
        renderer.render(group_path)


def test_rejects_unsupported_color_conversion(tmp_path):
    group_path, _, group = fixture_group(tmp_path)
    source = tmp_path / "source" / "cmyk.jpg"
    Image.new("CMYK", (700, 460), (20, 30, 40, 10)).save(source)
    group["source_path"] = str(source)
    save_group(group_path, group)
    with pytest.raises(ValueError, match="Unsupported source mode CMYK"):
        renderer.render(group_path)
    assert list(group_path.parent.iterdir()) == [group_path]


def test_scalable_pillow_font_fallback(monkeypatch):
    original_truetype = ImageFont.truetype

    def no_system_font(font, *args, **kwargs):
        if isinstance(font, (str, bytes, Path)):
            raise OSError("No external fonts")
        return original_truetype(font, *args, **kwargs)

    monkeypatch.setattr(ImageFont, "truetype", no_system_font)
    font = renderer.choose_font(60)
    assert isinstance(font, ImageFont.FreeTypeFont)
    assert font.getbbox("1")[3] > font.getbbox("1")[1]
