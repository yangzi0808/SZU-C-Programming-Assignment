#!/usr/bin/env python3
"""Batch-export Word files to PDFs outside the user profile and report page counts."""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
import time
import uuid
from datetime import datetime
from pathlib import Path

import psutil
import winreg


ADDIN_KEY = r"Software\Microsoft\Office\Word\Addins\MSOfficePLUS"
LOAD_BEHAVIOR = "LoadBehavior"


def word_pids() -> set[int]:
    return {
        process.pid
        for process in psutil.process_iter(["pid", "name"])
        if (process.info.get("name") or "").lower() == "winword.exe"
    }


def read_load_behavior() -> tuple[int | None, int | None]:
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, ADDIN_KEY, 0, winreg.KEY_READ) as key:
            value, value_type = winreg.QueryValueEx(key, LOAD_BEHAVIOR)
            return int(value), int(value_type)
    except FileNotFoundError:
        return None, None


def set_load_behavior(value: int | None, value_type: int | None) -> None:
    if value is None or value_type is None:
        return
    with winreg.CreateKeyEx(winreg.HKEY_CURRENT_USER, ADDIN_KEY, 0, winreg.KEY_SET_VALUE) as key:
        winreg.SetValueEx(key, LOAD_BEHAVIOR, 0, value_type, value)


def terminate_new_word_processes(baseline: set[int], started_at: float) -> list[int]:
    killed: list[int] = []
    for process in psutil.process_iter(["pid", "name", "create_time"]):
        try:
            if (process.info.get("name") or "").lower() != "winword.exe":
                continue
            if process.pid in baseline or float(process.info.get("create_time", 0)) < started_at - 1:
                continue
            process.terminate()
            killed.append(process.pid)
        except (psutil.NoSuchProcess, psutil.AccessDenied):
            continue
    deadline = time.monotonic() + 5
    while time.monotonic() < deadline:
        alive = []
        for pid in killed:
            try:
                process = psutil.Process(pid)
                if process.is_running():
                    alive.append(process)
            except psutil.NoSuchProcess:
                continue
        if not alive:
            break
        for process in alive:
            try:
                process.kill()
            except psutil.NoSuchProcess:
                pass
        time.sleep(0.2)
    return killed


def worker(job_path: Path) -> int:
    job = json.loads(job_path.read_text(encoding="utf-8"))
    original_addin = read_load_behavior()
    report_path = Path(job["worker_report"])
    results: list[dict] = []
    word = None

    try:
        if original_addin[0] is not None:
            set_load_behavior(0, original_addin[1])

        import win32com.client

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        for entry in job["documents"]:
            started = time.monotonic()
            document = None
            result = {
                "source": entry["source"],
                "copy": entry["copy"],
                "pdf": entry["pdf"],
                "ok": False,
            }
            try:
                document = word.Documents.Open(entry["copy"], False, False, False)
                document.Repaginate()
                pages = int(document.ComputeStatistics(2))
                output = Path(entry["pdf"])
                output.parent.mkdir(parents=True, exist_ok=True)
                if output.exists():
                    output.unlink()
                method = "SaveAs2"
                try:
                    document.SaveAs2(str(output), 17)
                except Exception:
                    method = "ExportAsFixedFormat"
                    if output.exists():
                        output.unlink()
                    document.ExportAsFixedFormat(str(output), 17)
                if not output.is_file() or output.stat().st_size == 0:
                    raise RuntimeError("Word reported success but the PDF was not written")
                result.update(
                    {
                        "ok": True,
                        "pages": pages,
                        "bytes": output.stat().st_size,
                        "method": method,
                    }
                )
            except Exception as error:
                result["error"] = f"{type(error).__name__}: {error}"
            finally:
                if document is not None:
                    try:
                        document.Close(0)
                    except Exception:
                        pass
                result["elapsed_sec"] = round(time.monotonic() - started, 2)
                results.append(result)
    finally:
        if word is not None:
            try:
                word.Quit(False)
            except Exception:
                pass
        set_load_behavior(original_addin[0], original_addin[1])

    report_path.write_text(
        json.dumps({"ok": all(item.get("ok") for item in results), "documents": results}, ensure_ascii=False, indent=2)
        + "\n",
        encoding="utf-8",
    )
    return 0 if all(item.get("ok") for item in results) else 1


def export_batch(inputs: list[Path], output_dir: Path, timeout: float) -> dict:
    run_id = datetime.now().strftime("%Y%m%d-%H%M%S") + "-" + uuid.uuid4().hex[:8]
    run_dir = output_dir.resolve() / run_id
    run_dir.mkdir(parents=True, exist_ok=False)

    baseline_word = word_pids()
    original_addin = read_load_behavior()
    documents = []
    for index, source in enumerate(inputs):
        source = source.resolve()
        if not source.is_file():
            raise FileNotFoundError(source)
        copy = run_dir / f"doc_{index:03d}.docx"
        pdf = run_dir / f"doc_{index:03d}.pdf"
        shutil.copy2(source, copy)
        documents.append(
            {
                "source": str(source),
                "copy": str(copy),
                "pdf": str(pdf),
            }
        )

    job_path = run_dir / "job.json"
    worker_report = run_dir / "worker_report.json"
    job_path.write_text(
        json.dumps(
            {"documents": documents, "worker_report": str(worker_report)},
            ensure_ascii=False,
            indent=2,
        )
        + "\n",
        encoding="utf-8",
    )

    started_at = time.time()
    process = subprocess.Popen(
        [sys.executable, str(Path(__file__).resolve()), "--worker", str(job_path)],
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
    )
    timed_out = False
    try:
        stdout, stderr = process.communicate(timeout=timeout)
    except subprocess.TimeoutExpired:
        timed_out = True
        process.kill()
        stdout, stderr = process.communicate()
    finally:
        try:
            set_load_behavior(original_addin[0], original_addin[1])
        finally:
            if timed_out:
                terminate_new_word_processes(baseline_word, started_at)

    if worker_report.is_file():
        report = json.loads(worker_report.read_text(encoding="utf-8"))
    else:
        report = {
            "ok": False,
            "documents": [
                {
                    "source": item["source"],
                    "pdf": item["pdf"],
                    "ok": False,
                    "error": "worker timed out or did not write a report",
                }
                for item in documents
            ],
        }
    report.update(
        {
            "run_dir": str(run_dir),
            "timed_out": timed_out,
            "worker_returncode": process.returncode,
            "worker_stdout": stdout.strip(),
            "worker_stderr": stderr.strip(),
            "addin_load_behavior_restored": read_load_behavior()[0] == original_addin[0],
        }
    )
    report["ok"] = bool(report.get("ok")) and not timed_out and process.returncode == 0
    final_report = run_dir / "export_report.json"
    final_report.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    report["report"] = str(final_report)
    return report


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--worker", type=Path)
    parser.add_argument("--inputs", nargs="+", type=Path)
    parser.add_argument("--output-dir", type=Path, default=Path(r"C:\CodexTmp"))
    parser.add_argument("--timeout", type=float, default=120.0)
    args = parser.parse_args()

    if args.worker:
        return worker(args.worker)
    if not args.inputs:
        parser.error("--inputs is required")
    try:
        report = export_batch(args.inputs, args.output_dir, args.timeout)
    except Exception as error:
        print(
            json.dumps(
                {"ok": False, "error_type": type(error).__name__, "error": str(error)},
                ensure_ascii=False,
                indent=2,
            )
        )
        return 1
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["ok"] else 1


if __name__ == "__main__":
    raise SystemExit(main())
