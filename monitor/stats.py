# -*- coding: utf-8 -*-
"""Live Kobo stats for the plastic bottles panel monitor."""
from __future__ import annotations

import json
import os
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent

PANELS = (
    {
        "key": "P1",
        "uid": "aeNvYcFcyZoqeFdoNJe4bs",
        "label": "Panel 1",
        "order": "N1 330 vs C1 330, then N2 550 vs C2 550",
    },
    {
        "key": "P2",
        "uid": "a6SFZy9pGWsXRRH2VAKcHL",
        "label": "Panel 2",
        "order": "C1 330 vs N1 330, then C2 550 vs N2 550",
    },
    {
        "key": "P3",
        "uid": "aEFJPw3FZn75xBnTcotgyK",
        "label": "Panel 3",
        "order": "N2 550 vs C2 550, then N1 330 vs C1 330",
    },
    {
        "key": "P4",
        "uid": "aUTxWxJF2acApGNiXgKB2A",
        "label": "Panel 4",
        "order": "C2 550 vs N2 550, then C1 330 vs N1 330",
    },
)

TARGET_TOTAL = 80
TARGET_PANEL = 20

QUOTAS = (
    {
        "key": "S3",
        "label": "S3. Gender",
        "field": ("S3",),
        "base": "completed",
        "options": (
            {"code": "1", "label": "Female", "aliases": ("female", "أنثى"), "target_pct": 50, "target_n": 10},
            {"code": "2", "label": "Male", "aliases": ("male", "ذكر"), "target_pct": 50, "target_n": 10},
        ),
    },
    {
        "key": "S4",
        "label": "S4. Age",
        "field": ("S4_group/S4", "S4"),
        "base": "completed",
        "options": (
            {"code": "1", "label": "20-25 years old", "aliases": ("20-25 years old", "20-25 سنة"), "target_pct": 20, "target_n": 4},
            {"code": "2", "label": "26-30 years old", "aliases": ("26-30 years old", "26-30 سنة"), "target_pct": 30, "target_n": 6},
            {"code": "3", "label": "31-40 years old", "aliases": ("31-40 years old", "31-40 سنة"), "target_pct": 30, "target_n": 6},
            {"code": "4", "label": "41-50 years old", "aliases": ("41-50 years old", "41-50 سنة"), "target_pct": 20, "target_n": 4},
        ),
    },
    {
        "key": "S5",
        "label": "S5. Nationality",
        "field": ("S5",),
        "base": "completed",
        "options": (
            {"code": "1", "label": "Saudi Local", "aliases": ("saudi local", "سعودي"), "target_pct": 70, "target_n": 14},
            {"code": "2", "label": "Expat Arab", "aliases": ("expat arab", "عربي مقيم"), "target_pct": 30, "target_n": 6},
        ),
    },
    {
        "key": "S6",
        "label": "S6. City",
        "field": ("S6",),
        "base": "completed",
        "options": (
            {"code": "1", "label": "Riyadh", "aliases": ("riyadh", "الرياض"), "target_pct": 50, "target_n": 10},
            {"code": "2", "label": "Jeddah", "aliases": ("jeddah", "جدة"), "target_pct": 50, "target_n": 10},
        ),
    },
    {
        "key": "S10a",
        "label": "S10a. Nova consumption",
        "field": ("S10a",),
        "base": "answered",
        "options": (
            {
                "code": "1",
                "label": "Alone without any other brand. I only buy Nova at home",
                "aliases": (
                    "alone without any other brand. i only buy nova at home",
                    "بمفردها دون أي علامة تجارية أخرى. أشتري نوفا فقط في المنزل",
                ),
                "target_pct": 50,
                "target_n": None,
            },
            {
                "code": "2",
                "label": "Consume Nova but consume other brands also",
                "aliases": (
                    "consume nova but consume other brands also",
                    "أستهلك نوفا ولكن أستهلك علامات تجارية أخرى أيضاً",
                ),
                "target_pct": 30,
                "target_n": None,
            },
            {
                "code": "3",
                "label": "Do not consume Nova at all",
                "aliases": (
                    "do not consume nova at all",
                    "do not consumer nova at all",
                    "لا أستهلك نوفا على الإطلاق",
                ),
                "target_pct": 20,
                "target_n": None,
            },
        ),
    },
)


def load_dotenv_file(path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    if not path.exists():
        return values
    for line in path.read_text(encoding="utf-8").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        values[key.strip()] = val.strip().strip('"').strip("'")
    return values


def get_config() -> dict[str, str]:
    cfg: dict[str, str] = {}
    fallback_envs = (
        Path(r"C:\Users\user\Desktop\Projects Statometry\Diapers Project 2026 - QualLab\Diapers T1 vs T2 Testing (Diary) - 2026 - Quallab\Analytics\monitor\.env"),
        Path(r"C:\Users\user\Desktop\Projects Statometry\Diapers Project 2026 - QualLab\Diapers Product Testing (Test 1 x Test 2) - 2026 (Quallab)\monitor\.env"),
        ROOT / ".env",
    )
    for candidate in fallback_envs:
        cfg.update(load_dotenv_file(candidate))
    for key in ("KOBO_TOKEN", "KOBO_BASE", "P1_UID", "P2_UID", "P3_UID", "P4_UID"):
        if os.environ.get(key):
            cfg[key] = os.environ[key]
    if not cfg.get("KOBO_TOKEN"):
        raise RuntimeError("Missing config: KOBO_TOKEN")
    cfg.setdefault("KOBO_BASE", "https://kf.kobotoolbox.org")
    return cfg


def panel_uid(cfg: dict[str, str], panel: dict) -> str:
    return cfg.get(f"{panel['key']}_UID") or panel["uid"]


def kobo_get(cfg: dict[str, str], path: str) -> dict:
    url = f"{cfg['KOBO_BASE'].rstrip('/')}{path}"
    req = urllib.request.Request(
        url,
        headers={
            "Authorization": f"Token {cfg['KOBO_TOKEN']}",
            "Accept": "application/json",
        },
    )
    with urllib.request.urlopen(req, timeout=90) as resp:
        return json.loads(resp.read().decode("utf-8"))


def fetch_all_submissions(cfg: dict[str, str], uid: str) -> list[dict]:
    results: list[dict] = []
    start = 0
    page = 500
    while True:
        query = urllib.parse.urlencode({"format": "json", "limit": page, "start": start})
        data = kobo_get(cfg, f"/api/v2/assets/{uid}/data/?{query}")
        batch = data.get("results") or []
        results.extend(batch)
        total = int(data.get("count") or 0)
        start += len(batch)
        if not batch or start >= total:
            break
    return results


def first_value(row: dict, keys: tuple[str, ...]):
    for key in keys:
        if key in row and row[key] not in (None, ""):
            return row[key]
    return None


def pct(n: int, d: int) -> float:
    return round(100.0 * n / d, 1) if d else 0.0


def normalize_answer(value) -> str:
    if value is None:
        return ""
    return " ".join(str(value).strip().lower().split())


def match_option(value, option: dict) -> bool:
    raw = normalize_answer(value)
    if not raw:
        return False
    if raw == option["code"]:
        return True
    labels = [option["label"], *option.get("aliases", ())]
    for label in labels:
        normalized = normalize_answer(label)
        if not normalized:
            continue
        if raw == normalized or raw.startswith(normalized + " ") or raw.startswith(normalized + " —") or raw.startswith(normalized + " -"):
            return True
    return False


def is_complete(row: dict) -> bool:
    return first_value(row, ("Q16_2",)) not in (None, "")


def quota_block(rows: list[dict], quota: dict, completed_n: int) -> dict:
    answered_rows = [row for row in rows if first_value(row, quota["field"]) not in (None, "")]
    base_n = len(answered_rows) if quota["base"] == "answered" else completed_n
    options = []
    for option in quota["options"]:
        count = sum(1 for row in answered_rows if match_option(first_value(row, quota["field"]), option))
        options.append(
            {
                "code": option["code"],
                "label": option["label"],
                "count": count,
                "pct": pct(count, base_n),
                "target_pct": option["target_pct"],
                "target_n": option["target_n"],
            }
        )
    return {
        "key": quota["key"],
        "label": quota["label"],
        "base": quota["base"],
        "base_n": base_n,
        "answered": len(answered_rows),
        "options": options,
    }


def summarize_panel(panel: dict, rows: list[dict], uid: str) -> dict:
    completed_rows = [row for row in rows if is_complete(row)]
    completed = len(completed_rows)
    submissions = len(rows)
    terminated = submissions - completed
    quotas = [quota_block(completed_rows, quota, completed) for quota in QUOTAS]
    return {
        "key": panel["key"],
        "label": panel["label"],
        "order": panel["order"],
        "uid": uid,
        "submissions": submissions,
        "completed": completed,
        "terminated": terminated,
        "target": TARGET_PANEL,
        "remaining": max(TARGET_PANEL - completed, 0),
        "pct_of_target": pct(completed, TARGET_PANEL),
        "quotas": quotas,
    }


def combine_quotas(panels: list[dict]) -> list[dict]:
    combined = []
    for idx, quota in enumerate(QUOTAS):
        options = []
        answered = sum(panel["quotas"][idx]["answered"] for panel in panels)
        completed = sum(panel["completed"] for panel in panels)
        base_n = answered if quota["base"] == "answered" else completed
        for opt_idx, option in enumerate(quota["options"]):
            count = sum(panel["quotas"][idx]["options"][opt_idx]["count"] for panel in panels)
            target_n = None if option["target_n"] is None else option["target_n"] * 4
            options.append(
                {
                    "code": option["code"],
                    "label": option["label"],
                    "count": count,
                    "pct": pct(count, base_n),
                    "target_pct": option["target_pct"],
                    "target_n": target_n,
                }
            )
        combined.append(
            {
                "key": quota["key"],
                "label": quota["label"],
                "base": quota["base"],
                "base_n": base_n,
                "answered": answered,
                "options": options,
            }
        )
    return combined


def build_stats() -> dict:
    cfg = get_config()
    panels = []
    for panel in PANELS:
        uid = panel_uid(cfg, panel)
        rows = fetch_all_submissions(cfg, uid)
        panels.append(summarize_panel(panel, rows, uid))
    completed = sum(panel["completed"] for panel in panels)
    submissions = sum(panel["submissions"] for panel in panels)
    return {
        "ok": True,
        "generated_at": datetime.now(timezone.utc).isoformat(),
        "source": "Live from Kobo",
        "target_total": TARGET_TOTAL,
        "target_panel": TARGET_PANEL,
        "completed": completed,
        "submissions": submissions,
        "terminated": submissions - completed,
        "remaining": max(TARGET_TOTAL - completed, 0),
        "pct_of_target": pct(completed, TARGET_TOTAL),
        "panels": panels,
        "quotas_total": combine_quotas(panels),
    }


def build_stats_safe() -> tuple[dict, int]:
    try:
        return build_stats(), 200
    except urllib.error.HTTPError as exc:
        msg = exc.read().decode("utf-8", errors="replace")
        return {"ok": False, "error": f"Kobo HTTP {exc.code}", "detail": msg[:500]}, 502
    except Exception as exc:  # noqa: BLE001
        return {"ok": False, "error": str(exc)}, 500
