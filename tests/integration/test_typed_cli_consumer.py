"""Run the public CLI in a separate consumer process without monkeypatches."""

from __future__ import annotations

import json
from pathlib import Path
import subprocess
import sys

from tests.typed_cell_fixture import make_typed_cell_workbook


def test_real_cli_persists_typed_cells_from_an_external_working_directory(
    tmp_path: Path,
) -> None:
    path = make_typed_cell_workbook(tmp_path / "products.xlsx")
    output = tmp_path / "products.json"
    completed = subprocess.run(
        [
            sys.executable,
            "-m",
            "exstruct.cli.main",
            str(path),
            "--mode",
            "light",
            "--cell-value-mode",
            "typed",
            "--include-cell-formats",
            "--alpha-col",
            "--output",
            str(output),
        ],
        cwd=tmp_path,
        capture_output=True,
        text=True,
        timeout=60,
    )
    assert completed.returncode == 0, completed.stdout + completed.stderr
    payload = json.loads(output.read_text(encoding="utf-8"))
    rows = {row["r"]: row for row in payload["sheets"]["Probe"]["rows"]}
    assert rows[2]["c"]["A"] == "00123"
    assert type(rows[2]["c"]["B"]) is int
    assert rows[2]["cell_metadata"]["B"]["number_format"] == "00000"
    assert "N" not in rows[2]["c"]
    assert rows[2]["cell_metadata"]["N"]["error"] == "#N/A"
    assert rows[4]["c"]["C"] == ""
    assert rows[4]["c"]["F"] is False
    assert "I" not in rows[4]["c"]
    assert rows[4]["cell_metadata"]["I"]["cache_status"] == "missing"
