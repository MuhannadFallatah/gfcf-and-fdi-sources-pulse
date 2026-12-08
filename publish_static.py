# -*- coding: utf-8 -*-
from __future__ import annotations

import gzip
import json
import os
import re
import warnings
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Callable
from uuid import uuid4

from kpi_dashboard import MartService, RIYADH_TZ, WORKBOOK_PATH, download_bytes


ROOT = Path(__file__).resolve().parent
DOCS = ROOT / "docs"
DATA = DOCS / "data"
REFRESH_MINUTES = max(1, int(os.environ.get("KPI_REFRESH_MINUTES", "1440")))
PUBLISHED_STATUS_URL = "https://muhannadfallatah.github.io/gfcf-and-fdi-sources-pulse/data/status.json"
PUBLISHED_FACTS_URL = "https://muhannadfallatah.github.io/gfcf-and-fdi-sources-pulse/data/facts.json"
# The one-time KPI_01/KPI_02 -> KPI_17/KPI_18 renumbering is complete in every archive and history file, so
# KPI_01 and KPI_02 are now ordinary KPI ids; the rename machinery stays inert while this map is empty.
LEGACY_KPI_IDS: dict[str, str] = {}
LIVE_EXTRACTION_LABEL = "Live extraction succeeded"


def last_live_extractions(history_dir: Path, kpi_ids: set[str]) -> dict[str, str]:
    """Timestamp of each KPI's newest run that ended in a successful live extraction."""
    index_path = history_dir / "index.json"
    remaining = set(kpi_ids)
    found: dict[str, str] = {}
    if not remaining or not index_path.exists():
        return found
    index = json.loads(index_path.read_text(encoding="utf-8"))
    runs = index.get("runs") if isinstance(index, dict) else None
    if not isinstance(runs, list):
        raise ValueError(f"Invalid refresh history index: {index_path}")
    for run in runs:  # the index is newest first
        snapshot_path = history_dir / run["url"]
        if not snapshot_path.exists():
            continue
        entries = json.loads(snapshot_path.read_text(encoding="utf-8")).get("log", {}).get("entries", [])
        for entry in entries:
            kpi_id = entry.get("kpiId")
            if kpi_id in remaining and entry.get("label") == LIVE_EXTRACTION_LABEL and entry.get("timestamp"):
                found[kpi_id] = entry["timestamp"]
                remaining.discard(kpi_id)
        if not remaining:
            break
    return found


def add_last_extracted(snapshot: dict[str, Any], history_dir: Path) -> None:
    """Set lastExtracted on every KPI so a failed or paused KPI still shows its last successful extraction."""
    kpis = snapshot.get("kpis", [])
    earlier = last_live_extractions(
        history_dir,
        {kpi["id"] for kpi in kpis if kpi.get("refreshLabel") != LIVE_EXTRACTION_LABEL},
    )
    for kpi in kpis:
        kpi["lastExtracted"] = (
            kpi.get("lastChecked") or snapshot.get("lastRefresh")
            if kpi.get("refreshLabel") == LIVE_EXTRACTION_LABEL
            else earlier.get(kpi["id"])
        )


def add_change_status(snapshot: dict[str, Any], previous: dict[str, Any] | None) -> None:
    previous_kpis = {kpi["id"]: kpi for kpi in previous.get("kpis", [])} if previous else {}
    for kpi in snapshot["kpis"]:
        old = previous_kpis.get(kpi["id"], {})
        old_values = old.get("latestValues")
        current_values = kpi.get("latestValues")
        kpi["previousValues"] = old_values if isinstance(old_values, list) else []
        kpi["changeStatus"] = None
        if kpi["previousValues"] and isinstance(current_values, list) and current_values:
            old_measures = Counter((v.get("sourceTable"), v.get("unit"), v.get("value")) for v in old_values)
            current_measures = Counter((v.get("sourceTable"), v.get("unit"), v.get("value")) for v in current_values)
            kpi["changeStatus"] = "Updated" if old_measures != current_measures else "No Update"


def write_json(path: Path, payload: object) -> None:
    temporary = path.with_suffix(path.suffix + ".tmp")
    temporary.write_text(
        json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False) + "\n",
        encoding="utf-8",
    )
    temporary.replace(path)


def renumber_kpi_payload(
    status: dict[str, Any],
    facts: list[dict[str, Any]],
) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    for kpi in status.get("kpis", []):
        if isinstance(kpi, dict) and kpi.get("id") in LEGACY_KPI_IDS:
            kpi["id"] = LEGACY_KPI_IDS[kpi["id"]]
    for fact in facts:
        if isinstance(fact, dict) and fact.get("KPI_ID") in LEGACY_KPI_IDS:
            fact["KPI_ID"] = LEGACY_KPI_IDS[fact["KPI_ID"]]
    notice = status.get("notice")
    if isinstance(notice, str):
        status["notice"] = notice.replace("KPI 01", "KPI 17").replace("KPI 02", "KPI 18")
    return status, facts


def migrate_legacy_static_ids(docs_dir: Path) -> None:
    archive_dir = docs_dir / "archive"
    if archive_dir.exists():
        for archive_path in archive_dir.glob("*.json.gz"):
            with gzip.open(archive_path, "rt", encoding="utf-8") as archived_file:
                archived = json.load(archived_file)
            if not isinstance(archived, dict):
                raise ValueError(f"Invalid daily archive: {archive_path}")
            status = archived.get("status")
            facts = archived.get("facts")
            if isinstance(status, dict) and isinstance(facts, list):
                old_ids = any(
                    isinstance(kpi, dict) and kpi.get("id") in LEGACY_KPI_IDS
                    for kpi in status.get("kpis", [])
                ) or any(
                    isinstance(fact, dict) and fact.get("KPI_ID") in LEGACY_KPI_IDS
                    for fact in facts
                )
                if old_ids:
                    archived["status"], archived["facts"] = renumber_kpi_payload(status, facts)
                    temporary = archive_path.with_suffix(archive_path.suffix + ".tmp")
                    temporary.write_bytes(
                        gzip.compress(
                            json.dumps(
                                archived, ensure_ascii=False, indent=2, allow_nan=False
                            ).encode("utf-8"),
                            compresslevel=9,
                            mtime=0,
                        )
                    )
                    temporary.replace(archive_path)

    history_dir = docs_dir / "refresh-history"
    if history_dir.exists():
        for history_path in history_dir.glob("*.json"):
            if history_path.name == "index.json":
                continue
            history = json.loads(history_path.read_text(encoding="utf-8"))
            log = history.get("log") if isinstance(history, dict) else None
            entries = log.get("entries") if isinstance(log, dict) else None
            if not isinstance(entries, list):
                continue
            changed = False
            for entry in entries:
                if isinstance(entry, dict) and entry.get("kpiId") in LEGACY_KPI_IDS:
                    entry["kpiId"] = LEGACY_KPI_IDS[entry["kpiId"]]
                    changed = True
            if changed:
                write_json(history_path, history)


def build_refresh_log(snapshot: dict[str, Any], generated_at: str) -> dict[str, Any]:
    kpis = snapshot.get("kpis", [])
    entries = [
        {
            "timestamp": kpi.get("lastChecked") or snapshot.get("lastRefresh") or generated_at,
            "kpiId": kpi.get("id"),
            "kpiName": kpi.get("name"),
            "status": kpi.get("refreshStatus", "red"),
            "label": kpi.get("refreshLabel", "Unknown"),
            "observationCount": kpi.get("observationCount", 0),
            "latestObservation": kpi.get("latestObservation"),
            "detail": kpi.get("refreshNote") or kpi.get("extractionStatus") or "No extraction details",
        }
        for kpi in kpis
    ]
    return {
        "generatedAt": generated_at,
        "lastRefresh": snapshot.get("lastRefresh") or generated_at,
        "lastError": snapshot.get("lastError"),
        "summary": {
            "kpiCount": len(entries),
            "successCount": sum(entry["status"] == "green" for entry in entries),
            "pausedCount": sum(entry["status"] == "paused" for entry in entries),
            "failedCount": sum(entry["status"] == "red" for entry in entries),
        },
        "entries": entries,
    }


def archive_refresh_run(
    history_dir: Path,
    refresh_log: dict[str, Any],
    run_id: str,
    run_number: str,
    attempt: str,
    event: str,
) -> dict[str, Any]:
    generated_at = refresh_log["generatedAt"]
    timestamp = datetime.fromisoformat(generated_at).strftime("%Y%m%dT%H%M%S%z")
    safe_run_id = re.sub(r"[^A-Za-z0-9._-]", "-", run_id) or uuid4().hex
    history_dir.mkdir(parents=True, exist_ok=True)
    snapshot_name = f"{timestamp}-{safe_run_id}-{attempt}.json"
    snapshot_path = history_dir / snapshot_name
    index_path = history_dir / "index.json"
    record = {
        "historyId": f"{run_id}-{attempt}",
        "generatedAt": generated_at,
        "runId": run_id,
        "runNumber": run_number,
        "attempt": attempt,
        "event": event,
        "summary": refresh_log["summary"],
        "url": snapshot_name,
    }

    if snapshot_path.exists():
        existing = json.loads(snapshot_path.read_text(encoding="utf-8"))
        if existing != {"run": record, "log": refresh_log}:
            raise FileExistsError(f"Refresh history snapshot already exists: {snapshot_path}")
    else:
        write_json(snapshot_path, {"run": record, "log": refresh_log})

    if index_path.exists():
        index = json.loads(index_path.read_text(encoding="utf-8"))
        if not isinstance(index, dict) or not isinstance(index.get("runs"), list):
            raise ValueError(f"Invalid refresh history index: {index_path}")
    else:
        index = {"runs": []}

    runs_by_id = {
        entry.get("historyId", f"{entry['runId']}-{entry.get('attempt', '1')}"): entry
        for entry in index["runs"]
    }
    runs_by_id[record["historyId"]] = record
    index["runs"] = sorted(
        runs_by_id.values(),
        key=lambda entry: (entry["generatedAt"], entry["runId"], entry["attempt"]),
        reverse=True,
    )
    write_json(index_path, index)
    return record


def archive_daily_snapshot(
    archive_dir: Path,
    status: dict[str, Any],
    facts: list[dict[str, Any]],
    generated_at: str,
) -> dict[str, Any]:
    archive_date = datetime.fromisoformat(generated_at).date().isoformat()
    archive_dir.mkdir(parents=True, exist_ok=True)
    archive_path = archive_dir / f"{archive_date}.json.gz"
    index_path = archive_dir / "index.json"
    created = not archive_path.exists()

    if created:
        payload = {
            "archiveDate": archive_date,
            "archivedAt": generated_at,
            "factCount": len(facts),
            "status": status,
            "facts": facts,
        }
        temporary = archive_path.with_suffix(archive_path.suffix + ".tmp")
        temporary.write_bytes(
            gzip.compress(
                json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False).encode("utf-8"),
                compresslevel=9,
                mtime=0,
            )
        )
        temporary.replace(archive_path)

    if index_path.exists():
        index = json.loads(index_path.read_text(encoding="utf-8"))
        if not isinstance(index, dict) or not isinstance(index.get("snapshots"), list):
            raise ValueError(f"Invalid archive index: {index_path}")
    else:
        index = {"snapshots": []}

    snapshots = {item["date"]: item for item in index["snapshots"]}
    if archive_date not in snapshots:
        if not created:
            with gzip.open(archive_path, "rt", encoding="utf-8") as archived_file:
                archived = json.load(archived_file)
        else:
            archived = payload
        archived_status = archived["status"]
        snapshots[archive_date] = {
            "date": archive_date,
            "archivedAt": archived["archivedAt"],
            "factCount": archived["factCount"],
            "kpiCount": len(archived_status.get("kpis", [])),
            "url": f"{archive_date}.json.gz",
        }

    index["snapshots"] = sorted(snapshots.values(), key=lambda item: item["date"], reverse=True)
    write_json(index_path, index)
    return {
        "date": archive_date,
        "created": created,
        "factCount": snapshots[archive_date]["factCount"],
    }


def load_pre_refresh_snapshot(
    data_dir: Path,
    fallback_status: dict[str, Any],
    fallback_facts: list[dict[str, Any]],
    fetch: Callable[[str], bytes] = download_bytes,
) -> tuple[dict[str, Any], list[dict[str, Any]], bool]:
    try:
        status = json.loads(fetch(PUBLISHED_STATUS_URL))
        facts_payload = json.loads(fetch(PUBLISHED_FACTS_URL))
        facts = facts_payload.get("data") if isinstance(facts_payload, dict) else None
        if not isinstance(status, dict) or not isinstance(facts, list):
            raise ValueError("Published pre-refresh KPI status or facts have an invalid format.")
        status, facts = renumber_kpi_payload(status, facts)
        return status, facts, True
    except (OSError, ValueError) as error:
        warnings.warn(
            f"Could not load the current published dataset for pre-refresh archiving: {error}",
            RuntimeWarning,
        )

    archive_dir = data_dir.parent / "archive"
    archive_index = archive_dir / "index.json"
    if archive_index.exists():
        snapshots = json.loads(archive_index.read_text(encoding="utf-8")).get("snapshots")
        if isinstance(snapshots, list) and snapshots:
            with gzip.open(archive_dir / snapshots[0]["url"], "rt", encoding="utf-8") as archived_file:
                archived = json.load(archived_file)
            if isinstance(archived.get("status"), dict) and isinstance(archived.get("facts"), list):
                status, facts = renumber_kpi_payload(archived["status"], archived["facts"])
                return status, facts, False

    status_path = data_dir / "status.json"
    facts_path = data_dir / "facts.json"
    if status_path.exists() and facts_path.exists():
        status = json.loads(status_path.read_text(encoding="utf-8"))
        facts_payload = json.loads(facts_path.read_text(encoding="utf-8"))
        facts = facts_payload.get("data") if isinstance(facts_payload, dict) else None
        if not isinstance(status, dict) or not isinstance(facts, list):
            raise ValueError(f"Invalid previously published KPI data in {data_dir}.")
        status, facts = renumber_kpi_payload(status, facts)
        return status, facts, False

    status, facts = renumber_kpi_payload(fallback_status, fallback_facts)
    return status, facts, False


def last_successful_archive_facts(archive_dir: Path, kpi_ids: set[str]) -> list[dict[str, Any]]:
    index_path = archive_dir / "index.json"
    if not index_path.exists() or not kpi_ids:
        return []

    index = json.loads(index_path.read_text(encoding="utf-8"))
    if not isinstance(index, dict) or not isinstance(index.get("snapshots"), list):
        raise ValueError(f"Invalid archive index: {index_path}")

    remaining = set(kpi_ids)
    retained: list[dict[str, Any]] = []
    for entry in index["snapshots"]:
        archive_path = archive_dir / entry["url"]
        with gzip.open(archive_path, "rt", encoding="utf-8") as archived_file:
            archived = json.load(archived_file)
        archived_status, archived_facts = renumber_kpi_payload(
            archived.get("status", {}),
            archived.get("facts", []),
        )
        archived_status = {
            kpi.get("id"): kpi
            for kpi in archived_status.get("kpis", [])
            if isinstance(kpi, dict)
        }
        successful_ids = {
            kpi_id
            for kpi_id in remaining
            if archived_status.get(kpi_id, {}).get("refreshStatus") in {"green", "paused"}
            and archived_status.get(kpi_id, {}).get("observationCount", 0) > 0
        }
        if not successful_ids:
            continue

        facts = [
            fact for fact in archived_facts
            if fact.get("KPI_ID") in successful_ids
        ]
        found_ids = {fact["KPI_ID"] for fact in facts}
        retained.extend(facts)
        remaining.difference_update(found_ids)
        if not remaining:
            break
    return retained


def main() -> None:
    DATA.mkdir(parents=True, exist_ok=True)
    migrate_legacy_static_ids(DOCS)
    service = MartService(WORKBOOK_PATH, REFRESH_MINUTES)
    generated_at = datetime.now(RIYADH_TZ).isoformat(timespec="seconds")
    archive_date = datetime.fromisoformat(generated_at).date().isoformat()
    pre_refresh_status, pre_refresh_facts, has_published_snapshot = load_pre_refresh_snapshot(
        DATA,
        service.snapshot(),
        service.facts_for(),
    )
    archive = archive_daily_snapshot(
        DOCS / "archive",
        pre_refresh_status,
        pre_refresh_facts,
        generated_at,
    )

    previous_kpi18_status = next(
        (kpi for kpi in pre_refresh_status.get("kpis", []) if kpi.get("id") == "KPI_18"),
        {},
    )
    result = service.refresh(
        live=True,
        kpi18_history_complete=bool(
            previous_kpi18_status.get("historicalHistoryComplete", False)
        ),
    )
    if not result["ok"]:
        raise RuntimeError(result["message"])

    post_refresh = service.snapshot()
    published_kpi_ids = {fact.get("KPI_ID") for fact in pre_refresh_facts}
    missing_kpis = {
        kpi["id"]
        for kpi in post_refresh["kpis"]
        if kpi["refreshStatus"] in {"red", "paused"}
        and kpi["refreshLabel"] != "Excluded by request"
        and kpi["id"] not in published_kpi_ids
    }
    archived_facts = last_successful_archive_facts(DOCS / "archive", missing_kpis)
    service.retain_last_known_facts([*pre_refresh_facts, *archived_facts])
    snapshot = service.snapshot()
    add_last_extracted(snapshot, DOCS / "refresh-history")
    add_change_status(snapshot, pre_refresh_status if has_published_snapshot else None)
    status = {
        **snapshot,
        "generatedAt": generated_at,
        "hostingMode": "GitHub Pages static site",
        "liveApi": False,
        "notice": (
            snapshot["notice"]
            + " This GitHub Pages deployment serves static JSON; it does not provide a running Python API."
        ),
    }

    write_json(DATA / "status.json", status)
    refresh_log = build_refresh_log(status, generated_at)
    write_json(DATA / "refresh-logs.json", refresh_log)
    history_entry = archive_refresh_run(
        DOCS / "refresh-history",
        refresh_log,
        os.environ.get("GITHUB_RUN_ID", f"local-{uuid4().hex}"),
        os.environ.get("GITHUB_RUN_NUMBER", "local"),
        os.environ.get("GITHUB_RUN_ATTEMPT", "1"),
        os.environ.get("GITHUB_EVENT_NAME", "local"),
    )
    write_json(DATA / "facts.json", {"count": snapshot["factCount"], "data": service.facts_for()})

    kpi_dir = DATA / "kpi"
    kpi_dir.mkdir(exist_ok=True)
    for old in kpi_dir.glob("*.json"):
        old.unlink()
    for kpi in snapshot["kpis"]:
        rows = service.facts_for(kpi["id"])
        write_json(kpi_dir / f"{kpi['id']}.json", {"kpi": kpi, "count": len(rows), "data": rows})
    write_json(
        kpi_dir / "index.json",
        [
            {
                "id": kpi["id"],
                "name": kpi["name"],
                "refreshStatus": kpi["refreshStatus"],
                "observationCount": kpi["observationCount"],
                "url": f"{kpi['id']}.json",
            }
            for kpi in snapshot["kpis"]
        ],
    )

    excel_path = DATA / "Saudi_KPI_Extract.xlsx"
    excel_temp = excel_path.with_suffix(".xlsx.tmp")
    excel_temp.write_bytes(service.export_bytes())
    excel_temp.replace(excel_path)

    print(
        json.dumps(
            {
                "generatedAt": generated_at,
                "kpiCount": len(snapshot["kpis"]),
                "factCount": snapshot["factCount"],
                "greenCount": sum(kpi["refreshStatus"] == "green" for kpi in snapshot["kpis"]),
                "redCount": sum(kpi["refreshStatus"] == "red" for kpi in snapshot["kpis"]),
                "sourceWorkbook": str(WORKBOOK_PATH),
                "excelBytes": excel_path.stat().st_size,
                "archiveDate": archive["date"],
                "archiveCreated": archive["created"],
                "archiveFactCount": archive["factCount"],
                "refreshHistoryRun": history_entry["runId"],
            },
            ensure_ascii=False,
        )
    )


if __name__ == "__main__":
    main()
