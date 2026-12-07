import json
from pathlib import Path

from sbc.cli import main


def test_sbc_validate_passes_sample_spec(capsys) -> None:
    root = Path(__file__).resolve().parents[1]
    sample_specs = sorted((root / "samples").glob("*.json"))
    assert sample_specs
    rc = main(["validate", str(sample_specs[0]), "--json"])
    assert rc == 0
    payload = json.loads(capsys.readouterr().out)
    assert payload["valid"] is True
    assert payload["error_count"] == 0


def test_sbc_validate_rejects_invalid_spec(tmp_path: Path, capsys) -> None:
    bad = tmp_path / "bad.json"
    bad.write_text(json.dumps({"project": "demo"}), encoding="utf-8")
    rc = main(["validate", str(bad), "--json"])
    assert rc == 1
    payload = json.loads(capsys.readouterr().out)
    assert payload["valid"] is False
    assert payload["error_count"] >= 1
