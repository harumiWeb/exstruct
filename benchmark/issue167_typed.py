"""Compare Issue #167 legacy and typed extraction against an archived baseline."""

from __future__ import annotations

import argparse
from datetime import UTC, datetime
import hashlib
from importlib.metadata import PackageNotFoundError, version
from io import BytesIO
import json
import os
from pathlib import Path
import platform
import statistics
import subprocess
import sys
from tarfile import TarInfo, open as open_tar
from tempfile import TemporaryDirectory
from time import perf_counter
from typing import Any, Literal

ValueMode = Literal["legacy", "typed"]


def _peak_rss_bytes() -> int | None:
    """Return this process' lifetime peak RSS, normalized to bytes."""
    if os.name == "nt":
        import ctypes
        from ctypes import wintypes

        class MemoryCounters(ctypes.Structure):
            _fields_ = [
                ("cb", wintypes.DWORD),
                ("PageFaultCount", wintypes.DWORD),
                ("PeakWorkingSetSize", ctypes.c_size_t),
                ("WorkingSetSize", ctypes.c_size_t),
                ("QuotaPeakPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPagedPoolUsage", ctypes.c_size_t),
                ("QuotaPeakNonPagedPoolUsage", ctypes.c_size_t),
                ("QuotaNonPagedPoolUsage", ctypes.c_size_t),
                ("PagefileUsage", ctypes.c_size_t),
                ("PeakPagefileUsage", ctypes.c_size_t),
            ]

        kernel = ctypes.WinDLL("kernel32", use_last_error=True)
        psapi = ctypes.WinDLL("psapi", use_last_error=True)
        kernel.GetCurrentProcess.restype = wintypes.HANDLE
        psapi.GetProcessMemoryInfo.argtypes = [
            wintypes.HANDLE,
            ctypes.POINTER(MemoryCounters),
            wintypes.DWORD,
        ]
        psapi.GetProcessMemoryInfo.restype = wintypes.BOOL
        counters = MemoryCounters()
        counters.cb = ctypes.sizeof(counters)
        if psapi.GetProcessMemoryInfo(
            kernel.GetCurrentProcess(), ctypes.byref(counters), counters.cb
        ):
            return int(counters.PeakWorkingSetSize)
        return None
    try:
        import resource

        value = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        return int(value if sys.platform == "darwin" else value * 1024)
    except (ImportError, OSError):
        return None


def worker(
    path: Path,
    source_root: Path,
    cell_value_mode: ValueMode,
    include_cell_formats: bool,
    repeats: int,
) -> dict[str, Any]:
    """Measure one source tree and one value-mode in a clean child process."""
    source_root = source_root.resolve(strict=True)
    sys.path.insert(0, str(source_root / "src"))
    import_started = perf_counter()
    import exstruct

    import_ms = (perf_counter() - import_started) * 1000
    samples: list[dict[str, float]] = []
    serialized = ""
    for _ in range(repeats + 1):
        started = perf_counter()
        if cell_value_mode == "legacy":
            # Baseline source predates these keywords; avoid passing default flags.
            workbook = exstruct.extract(path, mode="light")
        else:
            workbook = exstruct.extract(
                path,
                mode="light",
                cell_value_mode="typed",
                include_cell_formats=include_cell_formats,
            )
        extract_ms = (perf_counter() - started) * 1000
        started = perf_counter()
        serialized = exstruct.serialize_workbook(workbook, fmt="json")
        serialize_ms = (perf_counter() - started) * 1000
        samples.append(
            {
                "extract_ms": extract_ms,
                "serialize_ms": serialize_ms,
                "total_ms": extract_ms + serialize_ms,
            }
        )
    loaded_modules = [
        name
        for name in ("openpyxl", "xlrd", "xlwings", "numpy", "scipy", "pandas")
        if name in sys.modules
    ]
    return {
        "source_root": str(source_root),
        "package_file": str(Path(exstruct.__file__).resolve()),
        "mode": "light",
        "requested_backend": "default light route (OOXML with existing fallback policy)",
        "cell_value_mode": cell_value_mode,
        "include_cell_formats": include_cell_formats,
        "import_ms": import_ms,
        "first": samples[0],
        "repeated": samples[1:],
        "repeated_median": {
            metric: statistics.median(item[metric] for item in samples[1:])
            for metric in samples[0]
        },
        "peak_rss_bytes": _peak_rss_bytes(),
        "output_bytes": len(serialized.encode("utf-8")),
        "output_sha256": hashlib.sha256(serialized.encode("utf-8")).hexdigest(),
        "loaded_modules": loaded_modules,
    }


def _archive_source(ref: str, destination: Path) -> dict[str, str]:
    """Extract only tracked src files from a git ref into a private temp dir."""
    revision = subprocess.run(
        ["git", "rev-parse", ref],
        check=True,
        capture_output=True,
        text=True,
        cwd=Path(__file__).resolve().parents[1],
    ).stdout.strip()
    completed = subprocess.run(
        ["git", "archive", "--format=tar", ref, "src"],
        check=True,
        capture_output=True,
        cwd=Path(__file__).resolve().parents[1],
    )
    digest = hashlib.sha256(completed.stdout).hexdigest()
    with open_tar(fileobj=BytesIO(completed.stdout), mode="r:") as archive:
        for item in archive:
            if not isinstance(item, TarInfo) or not item.name.startswith("src/"):
                continue
            relative = Path(item.name)
            target = (destination / relative).resolve()
            if (
                destination.resolve() not in target.parents
                and target != destination.resolve()
            ):
                raise ValueError(f"Unexpected archive path: {item.name}")
            if item.isdir():
                target.mkdir(parents=True, exist_ok=True)
            elif item.isfile():
                target.parent.mkdir(parents=True, exist_ok=True)
                stream = archive.extractfile(item)
                if stream is not None:
                    target.write_bytes(stream.read())
    return {"ref": ref, "revision": revision, "archive_sha256": digest}


def _label_source(measurement: dict[str, Any], label: str) -> dict[str, Any]:
    """Replace verified local paths with portable source labels in artifacts."""
    result = dict(measurement)
    result.pop("source_root", None)
    result.pop("package_file", None)
    result["source"] = label
    return result


def _source_sha256(root: Path) -> str:
    """Hash Python source names and bytes to detect edits during measurement."""
    digest = hashlib.sha256()
    source_root = root / "src"
    for path in sorted(source_root.rglob("*.py")):
        relative = path.relative_to(root).as_posix().encode("utf-8")
        payload = path.read_bytes()
        digest.update(len(relative).to_bytes(4, "big"))
        digest.update(relative)
        digest.update(len(payload).to_bytes(8, "big"))
        digest.update(payload)
    return digest.hexdigest()


def _run_case(
    path: Path,
    source_root: Path,
    cell_value_mode: ValueMode,
    include_cell_formats: bool,
    repeats: int,
    timeout: float,
) -> dict[str, Any]:
    command = [
        sys.executable,
        str(Path(__file__).resolve()),
        "--worker",
        "--input",
        str(path.resolve(strict=True)),
        "--source-root",
        str(source_root.resolve(strict=True)),
        "--cell-value-mode",
        cell_value_mode,
        "--repeats",
        str(repeats),
    ]
    if include_cell_formats:
        command.append("--include-cell-formats")
    started = perf_counter()
    result = subprocess.run(
        command,
        cwd=source_root,
        capture_output=True,
        text=True,
        encoding="utf-8",
        check=True,
        timeout=timeout,
    )
    measurement = json.loads(result.stdout)
    measurement["worker_process_ms"] = (perf_counter() - started) * 1000
    expected_package = (source_root / "src" / "exstruct" / "__init__.py").resolve()
    if Path(measurement["package_file"]).resolve() != expected_package:
        raise RuntimeError(
            "Worker imported unexpected ExStruct source: "
            f"{measurement['package_file']} (expected {expected_package})"
        )
    return measurement


def run_benchmark(
    inputs: list[Path],
    baseline_ref: str,
    repeats: int,
    timeout: float,
) -> dict[str, Any]:
    """Compare archived legacy behavior with the current tree's three modes."""
    repository = Path(__file__).resolve().parents[1]
    source_hash_before = _source_sha256(repository)
    input_records = []
    with TemporaryDirectory(prefix="exstruct-issue167-baseline-") as temporary:
        baseline_root = Path(temporary)
        baseline_source = _archive_source(baseline_ref, baseline_root)
        for path in inputs:
            path = path.resolve(strict=True)
            before = _run_case(path, baseline_root, "legacy", False, repeats, timeout)
            after_legacy = _run_case(
                path, repository, "legacy", False, repeats, timeout
            )
            typed = _run_case(path, repository, "typed", False, repeats, timeout)
            typed_formats = _run_case(path, repository, "typed", True, repeats, timeout)
            if before["output_sha256"] != after_legacy["output_sha256"]:
                raise RuntimeError(f"Legacy output changed for {path}")
            input_records.append(
                {
                    "input": {
                        "name": path.name,
                        "sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
                        "size_bytes": path.stat().st_size,
                    },
                    "baseline_legacy": _label_source(before, "archived baseline src"),
                    "current_legacy": _label_source(
                        after_legacy, "current worktree src"
                    ),
                    "current_typed": _label_source(typed, "current worktree src"),
                    "current_typed_formats": _label_source(
                        typed_formats, "current worktree src"
                    ),
                }
            )
    source_hash_after = _source_sha256(repository)
    if source_hash_before != source_hash_after:
        raise RuntimeError("Source changed during benchmark measurement")
    revision = subprocess.run(
        ["git", "rev-parse", "HEAD"],
        check=True,
        capture_output=True,
        text=True,
        cwd=repository,
    ).stdout.strip()
    try:
        exstruct_version = version("exstruct")
    except PackageNotFoundError:
        exstruct_version = None
    return {
        "schema_version": 1,
        "recorded_at": datetime.now(UTC).isoformat(),
        "source": {
            "current_revision": revision,
            "current_dirty": bool(
                subprocess.run(
                    ["git", "status", "--porcelain"],
                    check=True,
                    capture_output=True,
                    text=True,
                    cwd=repository,
                ).stdout.strip()
            ),
            "current_src_sha256_before": source_hash_before,
            "current_src_sha256_after": source_hash_after,
            "source_stable_during_measurement": source_hash_before == source_hash_after,
            "baseline": baseline_source,
        },
        "environment": {
            "python": sys.version,
            "platform": platform.platform(),
            "exstruct_version": exstruct_version,
            "SKIP_COM_TESTS": os.environ.get("SKIP_COM_TESTS"),
        },
        "measurement_contract": {
            "mode": "light",
            "cold_process_per_case": True,
            "repeats_per_case": repeats,
            "includes_serialization": True,
            "legacy_output_hash_must_match": True,
        },
        "results": input_records,
    }


def run_representative_benchmark(
    repeats: int, timeout: float, baseline_ref: str = "69ed56c"
) -> dict[str, Any]:
    """Measure fixed workload categories plus one existing repository sample."""
    from .performance_fixtures import generate_fixtures

    repository = Path(__file__).resolve().parents[1]
    sample = repository / "tests" / "assets" / "multiple_print_ranges_4sheets.xlsx"
    if not sample.is_file():
        raise FileNotFoundError(f"Representative sample is missing: {sample}")
    with TemporaryDirectory(prefix="exstruct-issue167-fixtures-") as temporary:
        generated = generate_fixtures(Path(temporary))
        selected = {"small", "large", "sparse", "style-heavy", "table-heavy"}
        paths = [path for path in generated if path.stem in selected]
        paths.append(sample)
        result = run_benchmark(paths, baseline_ref, repeats, timeout)
    result["workload_set"] = [path.name for path in paths]
    return result


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--input", type=Path, nargs="+")
    parser.add_argument(
        "--representative",
        action="store_true",
        help="Use fixed small/large/sparse/style/table fixtures and a repository sample",
    )
    parser.add_argument("--baseline-ref", default="69ed56c")
    parser.add_argument("--repeats", type=int, default=3)
    parser.add_argument("--timeout", type=float, default=300.0)
    parser.add_argument("--output", type=Path)
    parser.add_argument("--worker", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--source-root", type=Path, help=argparse.SUPPRESS)
    parser.add_argument(
        "--cell-value-mode", choices=("legacy", "typed"), default="legacy"
    )
    parser.add_argument("--include-cell-formats", action="store_true")
    args = parser.parse_args(argv)
    if args.repeats < 1:
        parser.error("--repeats must be positive")
    if args.timeout <= 0:
        parser.error("--timeout must be positive")
    if args.include_cell_formats and args.cell_value_mode != "typed":
        parser.error("--include-cell-formats requires --cell-value-mode typed")
    try:
        if args.worker:
            if args.input is None or len(args.input) != 1 or args.source_root is None:
                parser.error("worker requires one --input and --source-root")
            result = worker(
                args.input[0],
                args.source_root,
                args.cell_value_mode,
                args.include_cell_formats,
                args.repeats,
            )
        else:
            if args.representative and args.input is not None:
                parser.error("--representative cannot be combined with --input")
            if args.representative:
                result = run_representative_benchmark(
                    args.repeats, args.timeout, args.baseline_ref
                )
            else:
                if args.input is None:
                    parser.error("--input is required")
                result = run_benchmark(
                    args.input, args.baseline_ref, args.repeats, args.timeout
                )
        encoded = (
            json.dumps(result, indent=2, ensure_ascii=True, allow_nan=False) + "\n"
        )
        if args.output is None:
            print(encoded, end="")
        else:
            args.output.parent.mkdir(parents=True, exist_ok=True)
            args.output.write_text(encoded, encoding="utf-8")
    except (OSError, ValueError, RuntimeError, subprocess.SubprocessError) as exc:
        print(f"Issue #167 benchmark failed: {exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
