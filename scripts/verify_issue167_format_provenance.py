"""Verify the measured AST fingerprint against an immutable formatted revision."""

from __future__ import annotations

import ast
import hashlib
import json
from pathlib import Path, PurePosixPath
import sys
from tempfile import TemporaryDirectory


def source_fingerprints(revision: str) -> tuple[str, dict[str, str]]:
    """Hash archived LF source bytes and its per-file Python ASTs."""
    repository = Path(__file__).resolve().parents[1]
    sys.path.insert(0, str(repository))
    from benchmark.issue167_typed import _archive_source

    with TemporaryDirectory(prefix="exstruct-issue167-provenance-") as temporary:
        root = Path(temporary)
        _archive_source(revision, root)
        files = {
            path.relative_to(root).as_posix(): path.read_bytes().replace(b"\r\n", b"\n")
            for path in (root / "src").rglob("*.py")
        }
    digest = hashlib.sha256()
    ast_hashes: dict[str, str] = {}
    for name, payload in sorted(files.items(), key=lambda item: PurePosixPath(item[0])):
        relative = name.encode("utf-8")
        digest.update(len(relative).to_bytes(4, "big"))
        digest.update(relative)
        digest.update(len(payload).to_bytes(8, "big"))
        digest.update(payload)
        tree = ast.dump(ast.parse(payload.decode("utf-8")))
        ast_hashes[name] = hashlib.sha256(tree.encode("utf-8")).hexdigest()
    return digest.hexdigest(), ast_hashes


def main() -> int:
    """Check the original measured AST record against the published revision."""
    repository = Path(__file__).resolve().parents[1]
    path = repository / "benchmark/baselines/issue167-format-provenance.json"
    record = json.loads(path.read_text(encoding="utf-8"))
    source_hash, ast_hashes = source_fingerprints(record["formatted_revision"])
    if source_hash != record["formatted_source_lf_sha256"]:
        raise RuntimeError("Archived formatted source does not match the recorded hash")
    if ast_hashes != record["measured_per_file_ast_sha256"]:
        raise RuntimeError("Formatted revision differs from the measured source ASTs")
    print(f"Formatting provenance verified: {len(ast_hashes)} Python sources")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
