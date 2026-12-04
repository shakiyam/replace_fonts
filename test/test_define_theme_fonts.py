import tempfile
import tomllib
from pathlib import Path

import pytest
from lxml import etree
from pptx import Presentation

from define_theme_fonts import (
    A_NS,
    EAST_ASIAN_SCRIPTS,
    FontPolicy,
    load_font_policy,
    update_theme_fonts,
)
from logger import Logger
from replace_fonts import main, process_pptx_file

POLICY_PATH = Path(__file__).parent / "policy.toml"
EXPECTED_POLICY = FontPolicy(
    major_latin="Arial",
    major_ea="Meiryo",
    minor_latin="Arial",
    minor_ea="Meiryo",
)
ORIGINAL_THEME = FontPolicy(
    major_latin="Calibri Light",
    major_ea="",
    minor_latin="Constantia",
    minor_ea="",
)
SAMPLE_PPTX = "sample1.pptx"


def _get_font_scheme(pptx_path: Path) -> etree._Element:
    prs = Presentation(str(pptx_path))
    for part in prs.part.package.iter_parts():
        if "theme" in part.content_type:
            root = etree.fromstring(part.blob)
            scheme = root.find(f".//{{{A_NS}}}fontScheme")
            if scheme is not None:
                return scheme
    msg = "No fontScheme found"
    raise ValueError(msg)


def _find_required(parent: etree._Element, path: str) -> etree._Element:
    element = parent.find(path)
    assert element is not None, f"{path} not found"
    return element


def test_load_valid() -> None:
    """Test that a valid TOML policy file is loaded correctly."""
    policy = load_font_policy(POLICY_PATH)
    assert policy == EXPECTED_POLICY


def test_load_empty_toml() -> None:
    """Test that an empty TOML file raises ValueError for missing keys."""
    with tempfile.TemporaryDirectory() as tmpdir:
        empty = Path(tmpdir) / "empty.toml"
        empty.write_text("")
        with pytest.raises(ValueError, match="missing"):
            load_font_policy(empty)


def test_load_missing_key() -> None:
    """Test that a TOML file with missing keys raises ValueError."""
    with tempfile.TemporaryDirectory() as tmpdir:
        bad = Path(tmpdir) / "bad.toml"
        bad.write_text('[theme_fonts.major]\nlatin = "X"\n')
        with pytest.raises(ValueError, match="missing"):
            load_font_policy(bad)


def test_load_theme_fonts_not_table() -> None:
    """Test that a non-table theme_fonts raises ValueError for missing keys."""
    with tempfile.TemporaryDirectory() as tmpdir:
        bad = Path(tmpdir) / "bad.toml"
        bad.write_text('theme_fonts = "Arial"\n')
        with pytest.raises(ValueError, match="missing"):
            load_font_policy(bad)


def test_load_non_string_value() -> None:
    """Test that a non-string font name raises ValueError."""
    with tempfile.TemporaryDirectory() as tmpdir:
        bad = Path(tmpdir) / "bad.toml"
        bad.write_text(
            '[theme_fonts.major]\nlatin = 1\nea = "Meiryo"\n'
            '[theme_fonts.minor]\nlatin = "Arial"\nea = "Meiryo"\n'
        )
        with pytest.raises(ValueError, match=r"strings: theme_fonts\.major\.latin$"):
            load_font_policy(bad)


def test_load_invalid_toml() -> None:
    """Test that a file with TOML syntax errors raises TOMLDecodeError."""
    with tempfile.TemporaryDirectory() as tmpdir:
        broken = Path(tmpdir) / "broken.toml"
        broken.write_text("[theme_fonts.major\n")
        with pytest.raises(tomllib.TOMLDecodeError):
            load_font_policy(broken)


@pytest.mark.parametrize("suffix", [".yaml", ".yml"])
def test_load_yaml_rejected(suffix: str) -> None:
    """Test that a YAML policy file is rejected with a hint to convert it to TOML."""
    with tempfile.TemporaryDirectory() as tmpdir:
        legacy = Path(tmpdir) / f"policy{suffix}"
        legacy.write_text("theme_fonts:\n  major:\n    latin: X\n")
        with pytest.raises(ValueError, match="TOML"):
            load_font_policy(legacy)


def test_load_file_not_found() -> None:
    """Test that a non-existent policy file raises FileNotFoundError."""
    with pytest.raises(FileNotFoundError):
        load_font_policy(Path("/nonexistent/policy.toml"))


def test_update_theme_fonts(workspace: tuple[Path, Path]) -> None:
    """Test that theme fonts are updated to policy values including EA scripts."""
    work_dir, _ = workspace
    pptx_path = work_dir / SAMPLE_PPTX

    scheme = _get_font_scheme(pptx_path)
    major = _find_required(scheme, f"{{{A_NS}}}majorFont")
    minor = _find_required(scheme, f"{{{A_NS}}}minorFont")
    assert (
        _find_required(major, f"{{{A_NS}}}latin").get("typeface")
        == ORIGINAL_THEME.major_latin
    )
    assert (
        _find_required(major, f"{{{A_NS}}}ea").get("typeface")
        == ORIGINAL_THEME.major_ea
    )
    assert (
        _find_required(minor, f"{{{A_NS}}}latin").get("typeface")
        == ORIGINAL_THEME.minor_latin
    )
    assert (
        _find_required(minor, f"{{{A_NS}}}ea").get("typeface")
        == ORIGINAL_THEME.minor_ea
    )

    prs = Presentation(str(pptx_path))
    log_path = pptx_path.with_suffix(".log")
    with open(log_path, "w") as log_file:
        update_theme_fonts(prs, EXPECTED_POLICY, Logger(log_file))
    prs.save(str(pptx_path))

    scheme = _get_font_scheme(pptx_path)
    major = _find_required(scheme, f"{{{A_NS}}}majorFont")
    minor = _find_required(scheme, f"{{{A_NS}}}minorFont")
    assert (
        _find_required(major, f"{{{A_NS}}}latin").get("typeface")
        == EXPECTED_POLICY.major_latin
    )
    assert (
        _find_required(major, f"{{{A_NS}}}ea").get("typeface")
        == EXPECTED_POLICY.major_ea
    )
    assert (
        _find_required(minor, f"{{{A_NS}}}latin").get("typeface")
        == EXPECTED_POLICY.minor_latin
    )
    assert (
        _find_required(minor, f"{{{A_NS}}}ea").get("typeface")
        == EXPECTED_POLICY.minor_ea
    )

    for script in EAST_ASIAN_SCRIPTS:
        major_font = _find_required(major, f"{{{A_NS}}}font[@script='{script}']")
        assert major_font.get("typeface") == EXPECTED_POLICY.major_ea
        minor_font = _find_required(minor, f"{{{A_NS}}}font[@script='{script}']")
        assert minor_font.get("typeface") == EXPECTED_POLICY.minor_ea


def test_update_theme_fonts_log_output(workspace: tuple[Path, Path]) -> None:
    """Test that theme font updates produce correct log output."""
    work_dir, _ = workspace
    pptx_path = work_dir / SAMPLE_PPTX

    prs = Presentation(str(pptx_path))
    log_path = pptx_path.with_suffix(".log")
    with open(log_path, "w") as log_file:
        update_theme_fonts(prs, EXPECTED_POLICY, Logger(log_file))

    log_content = log_path.read_text()
    old = ORIGINAL_THEME.major_latin
    assert f'Update theme major latin from "{old}"' in log_content
    for script in EAST_ASIAN_SCRIPTS:
        assert f"ea script {script}" in log_content


def test_update_theme_fonts_no_change(workspace: tuple[Path, Path]) -> None:
    """Test that re-applying the same policy produces no log output."""
    work_dir, _ = workspace
    pptx_path = work_dir / SAMPLE_PPTX

    prs = Presentation(str(pptx_path))
    log_path = pptx_path.with_suffix(".log")
    with open(log_path, "w") as log_file:
        update_theme_fonts(prs, EXPECTED_POLICY, Logger(log_file))

    with open(log_path, "w") as log_file:
        update_theme_fonts(prs, EXPECTED_POLICY, Logger(log_file))

    log_content = log_path.read_text()
    assert "Update theme" not in log_content


def test_code_font_preservation_with_font_policy(workspace: tuple[Path, Path]) -> None:
    """Test that code fonts are preserved when using font policy."""
    work_dir, _ = workspace
    pptx_path = work_dir / "sample4.pptx"

    process_pptx_file(
        pptx_path,
        preserve_code_fonts=True,
        font_policy=load_font_policy(POLICY_PATH),
    )

    log_content = pptx_path.with_suffix(".log").read_text()
    assert "Update theme" in log_content
    assert "Preserve" in log_content


def test_dry_run_does_not_modify_with_font_policy(workspace: tuple[Path, Path]) -> None:
    """Test that dry run with font policy does not modify the input file."""
    work_dir, _ = workspace
    pptx_path = work_dir / SAMPLE_PPTX
    original_content = pptx_path.read_bytes()

    process_pptx_file(
        pptx_path,
        preserve_code_fonts=True,
        dry_run=True,
        font_policy=load_font_policy(POLICY_PATH),
    )

    assert pptx_path.read_bytes() == original_content


def test_cli_with_font_policy(
    workspace: tuple[Path, Path], monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test that --font-policy CLI option updates theme fonts."""
    work_dir, _ = workspace
    pptx_path = work_dir / SAMPLE_PPTX

    args = [
        "replace_fonts.py",
        "--font-policy",
        str(POLICY_PATH),
        str(pptx_path),
    ]
    monkeypatch.setattr("sys.argv", args)

    exit_code = main()
    assert exit_code == 0

    scheme = _get_font_scheme(pptx_path)
    major = _find_required(scheme, f"{{{A_NS}}}majorFont")
    assert (
        _find_required(major, f"{{{A_NS}}}latin").get("typeface")
        == EXPECTED_POLICY.major_latin
    )


def test_cli_dry_run_with_font_policy(
    workspace: tuple[Path, Path], monkeypatch: pytest.MonkeyPatch
) -> None:
    """Test that --font-policy --dry-run CLI options work together."""
    work_dir, _ = workspace
    pptx_path = work_dir / SAMPLE_PPTX
    original_content = pptx_path.read_bytes()

    args = [
        "replace_fonts.py",
        "--font-policy",
        str(POLICY_PATH),
        "--dry-run",
        str(pptx_path),
    ]
    monkeypatch.setattr("sys.argv", args)

    exit_code = main()
    assert exit_code == 0
    assert pptx_path.read_bytes() == original_content

    log_content = pptx_path.with_suffix(".log").read_text()
    assert "Update theme" in log_content


def test_cli_with_invalid_font_policy(monkeypatch: pytest.MonkeyPatch) -> None:
    """Test that main() returns error for non-existent font policy file."""
    args = [
        "replace_fonts.py",
        "--font-policy",
        "/nonexistent/policy.toml",
        "dummy.pptx",
    ]
    monkeypatch.setattr("sys.argv", args)

    exit_code = main()

    assert exit_code == 1


def test_cli_with_malformed_font_policy(monkeypatch: pytest.MonkeyPatch) -> None:
    """Test that main() returns error for a font policy file with TOML syntax errors."""
    with tempfile.TemporaryDirectory() as tmpdir:
        broken = Path(tmpdir) / "broken.toml"
        broken.write_text("[theme_fonts.major\n")
        args = [
            "replace_fonts.py",
            "--font-policy",
            str(broken),
            "dummy.pptx",
        ]
        monkeypatch.setattr("sys.argv", args)

        exit_code = main()

    assert exit_code == 1
