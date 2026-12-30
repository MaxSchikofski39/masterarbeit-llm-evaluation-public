"""
retry_failed_responses_main.py
-------------------------
Liest fehlgeschlagene Calls aus 06_ratings/raw/Hauptdurchlauf/error_log.csv ein,
generiert genau diese Antworten mit ihren ursprünglichen response_ids neu,
hängt sie an blinded_responses.csv an und aktualisiert mapping_index.csv sowie error_log.csv.
"""

import csv
import shutil
import time
from datetime import datetime, timezone
from pathlib import Path

from generate_responses_main import (
    BLINDED_OUTPUT_PATH,
    ERROR_LOG_PATH,
    MAPPING_OUTPUT_PATH,
    append_to_csv,
    build_system_prompt,
    call_openai_model_with_retry,
    get_openai_client,
    load_config,
    load_prompts,
)

META_FIELDS = [
    "vignette_version",
    "access_mode",
    "criterion_catalog_version",
    "applicability_matrix_version",
]
BLINDED_FIELDS = [
    "response_id",
    "vignette_id",
    "prompt_type",
    "prompt_version",
    *META_FIELDS,
    "finish_reason",
    "response_text",
    "timestamp_utc",
]
MAPPING_FIELDS = [
    "response_id",
    "vignette_id",
    "prompt_type",
    "model_provider",
    "model_requested",
    "model_returned",
    "run_id",
    "seed",
    *META_FIELDS,
    "status",
    "finish_reason",
]
ERROR_FIELDS = [
    "response_id",
    "vignette_id",
    "prompt_type",
    "model_requested",
    "run_id",
    "seed",
    "reason_code",
    "error_message",
    "timestamp_utc",
]


def backup_existing_files():
    timestamp = datetime.now(timezone.utc).strftime("%Y%m%d_%H%M%S")
    backup_dir = BLINDED_OUTPUT_PATH.parent / f"backup_before_retry_{timestamp}"
    backup_dir.mkdir(parents=True, exist_ok=True)
    for path in (BLINDED_OUTPUT_PATH, MAPPING_OUTPUT_PATH, ERROR_LOG_PATH):
        if path.exists():
            shutil.copy2(path, backup_dir / path.name)
    print(f"Backup erstellt unter: {backup_dir}")


def read_csv_rows(path: Path) -> list[dict]:
    if not path.exists():
        return []
    with open(path, "r", encoding="utf-8", newline="") as f:
        return list(csv.DictReader(f))


def write_csv_rows(path: Path, fieldnames: list[str], rows: list[dict]):
    with open(path, "w", encoding="utf-8", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(rows)


def update_mapping_index(response_id: str, result: dict):
    rows = read_csv_rows(MAPPING_OUTPUT_PATH)
    for row in rows:
        if row["response_id"] == response_id:
            row["model_returned"] = result["model_version_returned"]
            row["status"] = "success"
            row["finish_reason"] = result["finish_reason"]
            break
    write_csv_rows(MAPPING_OUTPUT_PATH, MAPPING_FIELDS, rows)


def update_error_log_entry(response_id: str, resolved: bool, result: dict | None = None, timestamp: str = ""):
    rows = read_csv_rows(ERROR_LOG_PATH)
    if resolved:
        rows = [r for r in rows if r["response_id"] != response_id]
    elif result is not None:
        for row in rows:
            if row["response_id"] == response_id:
                row["reason_code"] = result["reason_code"]
                row["error_message"] = result["error_message"]
                row["timestamp_utc"] = timestamp
                break
    write_csv_rows(ERROR_LOG_PATH, ERROR_FIELDS, rows)


def retry_failed():
    if not ERROR_LOG_PATH.exists():
        print("Keine error_log.csv gefunden – nichts nachzuholen.")
        return

    config = load_config()
    versions = config["versions"]
    system_prompt = build_system_prompt(config)
    prompts = load_prompts(config["vignettes"]["included_ids"])

    # Zuordnung model_id -> (model_key, model_cfg)
    models_by_id = {
        cfg["model_id"]: (key, cfg) for key, cfg in config["models"].items()
    }

    existing_blinded_ids = {r["response_id"] for r in read_csv_rows(BLINDED_OUTPUT_PATH)}
    error_rows = [
        r for r in read_csv_rows(ERROR_LOG_PATH)
        if r["response_id"] not in existing_blinded_ids
    ]

    if not error_rows:
        print("Alle Einträge aus error_log.csv sind bereits in blinded_responses.csv vorhanden.")
        return

    backup_existing_files()
    client = get_openai_client()
    max_retries = 5  # etwas höherer Puffer für Cold-Starts bei qwen3.8-27b

    print(f"Starte Nachgenerierung für {len(error_rows)} fehlende Antworten...")
    n_recovered = 0

    for idx, err in enumerate(error_rows, start=1):
        response_id = err["response_id"].strip()
        vignette_id = err["vignette_id"].strip()
        prompt_type = err["prompt_type"].strip().upper()
        model_requested = err["model_requested"].strip()
        run_id = int(err["run_id"])
        seed = int(err["seed"]) if err["seed"].strip() != "" else None

        if model_requested not in models_by_id:
            raise RuntimeError(f"Modell '{model_requested}' nicht in pipeline_config_main.yaml gefunden.")

        model_key, model_cfg = models_by_id[model_requested]
        access_mode = model_cfg.get("access_mode") or config["execution"].get("access_mode")
        user_prompt = prompts[vignette_id][prompt_type]["prompt"]

        print(
            f"[{idx}/{len(error_rows)}] {response_id} | Vignette: {vignette_id} | "
            f"Prompt: {prompt_type} | Modell: {model_key} | Run: {run_id} | Seed: {seed}"
        )

        result = call_openai_model_with_retry(
            client, model_cfg, system_prompt, user_prompt, max_retries=max_retries, seed=seed
        )
        timestamp = datetime.now(timezone.utc).isoformat()

        if result["status"] == "success":
            if result["finish_reason"] != "stop":
                print(f"    [Hinweis] finish_reason='{result['finish_reason']}'")

            # 1. An blinded_responses.csv anhängen
            append_to_csv(BLINDED_OUTPUT_PATH, BLINDED_FIELDS, {
                "response_id": response_id,
                "vignette_id": vignette_id,
                "prompt_type": prompt_type,
                "prompt_version": versions["prompt_version"],
                "vignette_version": versions["vignette_version"],
                "access_mode": access_mode,
                "criterion_catalog_version": versions["criterion_catalog_version"],
                "applicability_matrix_version": versions["applicability_matrix_version"],
                "finish_reason": result["finish_reason"],
                "response_text": result["response_text"],
                "timestamp_utc": timestamp,
            })

            # 2. Bestehende Zeile in mapping_index.csv auf success aktualisieren
            update_mapping_index(response_id, result)

            # 3. Eintrag aus error_log.csv entfernen
            update_error_log_entry(response_id, resolved=True)
            n_recovered += 1
        else:
            update_error_log_entry(response_id, resolved=False, result=result, timestamp=timestamp)

        time.sleep(3.0)

    total_blinded = len(read_csv_rows(BLINDED_OUTPUT_PATH))
    remaining_errors = len(read_csv_rows(ERROR_LOG_PATH))
    print(
        f"\nFertig: {n_recovered}/{len(error_rows)} Antworten erfolgreich nachgeholt. "
        f"blinded_responses.csv hat jetzt {total_blinded} Zeilen, verbleibende Fehler: {remaining_errors}."
    )


if __name__ == "__main__":
    retry_failed()