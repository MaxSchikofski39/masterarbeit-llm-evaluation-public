"""
generate_responses_pilot_2.py
-----------------------------
Reproduzierbare API-Pipeline für Pilotdurchlauf 2 (minimal angepasst aus generate_responses.py).
Liest die unveränderte Konfiguration aus pipeline_config_main.yaml, führt unabhängige Runs durch
und exportiert die Daten strikt verblindet.

Design Pilot 2: 5 Vignetten (V01, V04, V07, V08, V09) x 1 Modell (model_a) x 1 Prompt (NPP) x 1 Run = 5 Antworten.

Ablage (relativ zum Projektstamm, abgeleitet aus dem Skriptpfad):
    05_pipeline/scripts/generate_responses_pilot_2.py   <- dieses Skript
    05_pipeline/config/pipeline_config_main.yaml
    02_vignettes/prompts_v3_cleaned.csv                         <- Spalten: vignette_id, persona_id, prompt_type, prompt
    06_ratings/raw/Pilot2/                              <- Ausgaben (*_pilot_2.csv)
"""

import os
import csv
import time
import yaml
import uuid
from datetime import datetime, timezone
from pathlib import Path
from dotenv import load_dotenv
from openai import OpenAI, APIError, APIConnectionError, RateLimitError

# Projektstamm = zwei Ebenen über 05_pipeline/scripts/
ROOT = Path(__file__).resolve().parents[2]

CONFIG_PATH = ROOT / "05_pipeline" / "config" / "pipeline_config_main.yaml"
PROMPTS_PATH = ROOT / "02_vignettes" / "prompts_v3_cleaned.csv"
BLINDED_OUTPUT_PATH = ROOT / "06_ratings" / "raw" / "Pilot2" / "blinded_responses_pilot_2.csv"
MAPPING_OUTPUT_PATH = ROOT / "06_ratings" / "raw" / "Pilot2" / "mapping_index_pilot_2.csv"
ERROR_LOG_PATH = ROOT / "06_ratings" / "raw" / "Pilot2" / "error_log_pilot_2.csv"

ALL_PROMPT_TYPES = ("NPP", "EBP")
PROMPT_TYPES = ("NPP",)
PILOT_VIGNETTE_IDS = ["V01", "V04", "V07", "V08", "V09"]
PILOT_MODEL_KEYS = ("model_a",)

# Erwartete Größe für Pilot 2 (5 Vignetten x 1 Modell x 1 Prompt x 1 Run)
CALIBRATION_EXPECTED = {"vignettes": 5, "models": 1, "runs": 1, "responses": 5}


# --------------------------------------------------------------------------- #
# Konfiguration & Eingabedaten
# --------------------------------------------------------------------------- #

def load_config():
    with open(CONFIG_PATH, "r", encoding="utf-8") as f:
        return yaml.safe_load(f)


def build_system_prompt(config) -> str:
    """
    Liefert den System-Prompt inkl. des verpflichtenden Global notice.
    Der Global notice wird aus config["prompts"]["global_notice"] gelesen und
    angehängt, falls er nicht bereits im system_prompt steht. Fehlt er in der
    Konfiguration oder enthält der System-Prompt noch Platzhalter ("ANPASSEN"),
    bricht die Pipeline ab.
    """
    prompts_cfg = config["prompts"]
    base = (prompts_cfg.get("system_prompt") or "").strip()
    notice = (prompts_cfg.get("global_notice") or "").strip()

    if "ANPASSEN" in base.upper():
        raise RuntimeError(
            "prompts.system_prompt enthält noch den Platzhalter 'ANPASSEN'. "
            "Bitte vor dem Start in pipeline_config_main.yaml bereinigen."
        )

    if not notice:
        raise RuntimeError(
            "prompts.global_notice fehlt in der Konfiguration. "
            "Der Global notice ist verpflichtend."
        )

    system_prompt = base if notice in base else f"{base}\n\n{notice}".strip()

    # Sicherheitsnetz: Notice muss im finalen Prompt enthalten sein
    if notice not in system_prompt:
        raise RuntimeError("Global notice ist nicht im finalen System-Prompt enthalten.")
    return system_prompt


def load_prompts(included_ids):
    """
    Liest prompts_v3_cleaned.csv und gibt {vignette_id: {"NPP": {...}, "EBP": {...}}} zurück
    – nur für die ausgewählten Vignetten.
    Der Text in der Spalte 'prompt' ist der vollständige User-Prompt
    (Fallbeschreibung + Frage) und wird unverändert übergeben.
    """
    if not PROMPTS_PATH.exists():
        raise FileNotFoundError(f"Prompt-Datei nicht gefunden: {PROMPTS_PATH}")

    required_cols = {"vignette_id", "persona_id", "prompt_type", "prompt"}
    prompts = {}

    with open(PROMPTS_PATH, "r", encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        missing_cols = required_cols - set(reader.fieldnames or [])
        if missing_cols:
            raise RuntimeError(f"Spalten fehlen in {PROMPTS_PATH.name}: {sorted(missing_cols)}")

        for row in reader:
            vid = row["vignette_id"].strip()
            ptype = row["prompt_type"].strip().upper()
            if ptype not in ALL_PROMPT_TYPES:
                raise RuntimeError(f"Unbekannter prompt_type '{ptype}' bei {vid}.")
            if ptype in prompts.setdefault(vid, {}):
                raise RuntimeError(f"Doppelter Eintrag für {vid} / {ptype} in {PROMPTS_PATH.name}.")
            text = row["prompt"].strip()
            if not text:
                raise RuntimeError(f"Leerer Prompt für {vid} / {ptype}.")
            prompts[vid][ptype] = {"persona_id": row["persona_id"].strip(), "prompt": text}

    selected = {}
    for vid in included_ids:
        if vid not in prompts:
            raise RuntimeError(f"Vignette {vid} aus der Konfiguration fehlt in {PROMPTS_PATH.name}.")
        missing_types = [p for p in PROMPT_TYPES if p not in prompts[vid]]
        if missing_types:
            raise RuntimeError(f"Für {vid} fehlen Prompts: {missing_types}.")
        selected[vid] = prompts[vid]
    return selected


def validate_design(config, vignette_ids):
    """Prüft Konfiguration vor dem ersten API-Call und gibt die erwartete Antwortzahl zurück."""
    exec_cfg = config["execution"]
    runs = exec_cfg["runs_per_model"]
    n_models = len(config["models"])
    n_vignettes = len(vignette_ids)

    if len(set(vignette_ids)) != n_vignettes:
        raise RuntimeError("vignettes.included_ids enthält Duplikate.")

    expected = n_vignettes * n_models * len(PROMPT_TYPES) * runs

    if exec_cfg.get("phase") == "calibration":
        c = CALIBRATION_EXPECTED
        if (n_vignettes, n_models, runs) != (c["vignettes"], c["models"], c["runs"]):
            raise RuntimeError(
                f"Phase 'calibration' erwartet {c['vignettes']} Vignetten x {c['models']} Modelle x "
                f"{len(PROMPT_TYPES)} Prompts x {c['runs']} Run = {c['responses']} Antworten, "
                f"die Konfiguration ergibt aber {n_vignettes} x {n_models} x {len(PROMPT_TYPES)} x {runs} = {expected}. "
                f"Bitte runs_per_model, Modelle und included_ids prüfen."
            )
    return expected


def get_openai_client() -> OpenAI:
    load_dotenv(Path(__file__).resolve().parent / ".env")
    load_dotenv()
    api_key = os.getenv("API_KEY")
    base_url = os.getenv("ACADEMIC_CLOUD_BASE_URL", "https://chat-ai.academiccloud.de/v1")
    if not api_key:
        raise RuntimeError("API_KEY nicht gefunden. Bitte .env prüfen.")
    return OpenAI(api_key=api_key, base_url=base_url)


# --------------------------------------------------------------------------- #
# API-Call
# --------------------------------------------------------------------------- #

def call_openai_model_with_retry(client, model_cfg, system_prompt, user_prompt, max_retries):
    """Führt einen API-Call mit Fehlerbehandlung und Backoff aus."""
    params = model_cfg["parameters"]
    request_kwargs = {
        "model": model_cfg["model_id"],
        "messages": [
            {"role": "system", "content": system_prompt},
            {"role": "user", "content": user_prompt}
        ],
        "temperature": params["temperature"],
    }

    # Reasoning-Modelle (z.B. o1-preview, gpt-5) nutzen max_completion_tokens
    if "o1" in model_cfg["model_id"] or "gpt-5" in model_cfg["model_id"]:
        request_kwargs["max_completion_tokens"] = params["max_tokens"]
        request_kwargs.pop("temperature", None)  # Reasoning-Modelle unterstützen oft keine manuelle Temperature
    else:
        request_kwargs["max_tokens"] = params["max_tokens"]
        if params.get("top_p") is not None:
            request_kwargs["top_p"] = params["top_p"]
        if params.get("seed") is not None:
            request_kwargs["seed"] = params["seed"]

    last_error = ""
    reason_code = ""

    for attempt in range(1, max_retries + 1):
        start_time = time.monotonic()
        try:
            response = client.chat.completions.create(**request_kwargs)
            duration = time.monotonic() - start_time
            finish_reason = response.choices[0].finish_reason or ""
            return {
                "status": "success",
                "response_text": response.choices[0].message.content or "",
                "model_version_returned": response.model,
                "duration_seconds": round(duration, 3),
                "finish_reason": finish_reason,
                "reason_code": finish_reason
            }
        except RateLimitError as e:
            reason_code, last_error = "RATE_LIMIT", str(e)
        except APIConnectionError as e:
            reason_code, last_error = "CONNECTION_ERROR", str(e)
        except APIError as e:
            # Hier könnten z.B. Inhaltsfilter triggern
            reason_code, last_error = "API_ERROR", str(e)
        except Exception as e:
            reason_code, last_error = "UNKNOWN_ERROR", str(e)

        wait_time = 5.0 * (2 ** (attempt - 1))
        print(f"    [Fehler: {reason_code}] {last_error} | Warte {wait_time}s (Versuch {attempt}/{max_retries})")
        time.sleep(wait_time)

    return {
        "status": "error",
        "response_text": "",
        "model_version_returned": "",
        "duration_seconds": 0.0,
        "finish_reason": "",
        "reason_code": reason_code,
        "error_message": last_error
    }


# --------------------------------------------------------------------------- #
# CSV-Helfer
# --------------------------------------------------------------------------- #

def init_csv(path, fieldnames):
    """Erstellt die CSV mit Headern, falls sie nicht existiert."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    if not path.exists() or path.stat().st_size == 0:
        with open(path, "w", newline="", encoding="utf-8") as f:
            writer = csv.DictWriter(f, fieldnames=fieldnames)
            writer.writeheader()


def append_to_csv(path, fieldnames, data):
    with open(path, "a", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writerow(data)


# --------------------------------------------------------------------------- #
# Pipeline
# --------------------------------------------------------------------------- #

def run_pipeline():
    config = load_config()
    config["models"] = {k: v for k, v in config["models"].items() if k in PILOT_MODEL_KEYS}

    # Versions-/Tracking-Metadaten (alle zwingend; KeyError = fehlende Konfiguration)
    versions = config["versions"]
    prompt_version = versions["prompt_version"]
    vignette_version = versions["vignette_version"]
    criterion_catalog_version = versions["criterion_catalog_version"]
    applicability_matrix_version = versions["applicability_matrix_version"]

    system_prompt = build_system_prompt(config)
    vignette_ids = PILOT_VIGNETTE_IDS
    prompts = load_prompts(vignette_ids)
    runs = config["execution"]["runs_per_model"]
    expected_total = validate_design(config, vignette_ids)
    max_retries = 3

    # Client einmalig hier initialisieren (nutzt für beide Modelle den gemeinsamen API_KEY)
    client = get_openai_client()

    # CSV-Header definieren
    # (prompt_type in beiden Dateien, siehe Hinweis zur Verblindung;
    #  finish_reason in beiden Dateien, damit abgeschnittene Ausgaben sofort erkennbar sind)
    meta_fields = ["vignette_version", "access_mode", "criterion_catalog_version", "applicability_matrix_version"]
    blinded_fields = ["response_id", "vignette_id", "prompt_type", "prompt_version",
                      *meta_fields, "finish_reason", "response_text", "timestamp_utc"]
    mapping_fields = ["response_id", "vignette_id", "prompt_type", "model_provider", "model_requested",
                      "model_returned", "run_id", *meta_fields, "status", "finish_reason"]
    error_fields = ["response_id", "vignette_id", "prompt_type", "model_requested", "run_id",
                    "reason_code", "error_message", "timestamp_utc"]

    init_csv(BLINDED_OUTPUT_PATH, blinded_fields)
    init_csv(MAPPING_OUTPUT_PATH, mapping_fields)
    init_csv(ERROR_LOG_PATH, error_fields)

    print(f"Starte Pipeline (Phase: {config['execution'].get('phase', 'n/a')}): "
          f"{len(vignette_ids)} Vignetten, {len(PROMPT_TYPES)} Prompt-Bedingungen, "
          f"{len(config['models'])} Modelle, {runs} Run(s) pro Modell "
          f"-> {expected_total} Antworten erwartet.")

    n_done = 0
    for vignette_id in vignette_ids:
        for prompt_type in PROMPT_TYPES:  # NPP
            user_prompt = prompts[vignette_id][prompt_type]["prompt"]

            for model_key, model_cfg in config["models"].items():
                access_mode = model_cfg.get("access_mode") or config["execution"].get("access_mode")
                if not access_mode:
                    raise RuntimeError(f"access_mode fehlt für Modell '{model_key}' (und in execution).")

                for run_id in range(1, runs + 1):
                    response_id = f"RESP_{uuid.uuid4().hex[:8].upper()}"
                    n_done += 1
                    print(f"[{n_done}/{expected_total}] {response_id} | Vignette: {vignette_id} | "
                          f"Prompt: {prompt_type} | Modell: {model_key} | Run: {run_id}")

                    result = call_openai_model_with_retry(client, model_cfg, system_prompt, user_prompt, max_retries)

                    if result["status"] == "success" and result["finish_reason"] != "stop":
                        print(f"    [Hinweis] Ungewöhnlicher Beendigungsgrund: finish_reason='{result['finish_reason']}'")

                    timestamp = datetime.now(timezone.utc).isoformat()

                    meta = {
                        "vignette_version": vignette_version,
                        "access_mode": access_mode,
                        "criterion_catalog_version": criterion_catalog_version,
                        "applicability_matrix_version": applicability_matrix_version,
                    }

                    # 1. Schreibe das geheime Mapping (Entblindungs-Schlüssel)
                    append_to_csv(MAPPING_OUTPUT_PATH, mapping_fields, {
                        "response_id": response_id,
                        "vignette_id": vignette_id,
                        "prompt_type": prompt_type,
                        "model_provider": model_cfg["provider"],
                        "model_requested": model_cfg["model_id"],
                        "model_returned": result["model_version_returned"],
                        "run_id": run_id,
                        **meta,
                        "status": result["status"],
                        "finish_reason": result["finish_reason"]
                    })

                    # 2. Schreibe die verblindeten Antworten
                    if result["status"] == "success":
                        append_to_csv(BLINDED_OUTPUT_PATH, blinded_fields, {
                            "response_id": response_id,
                            "vignette_id": vignette_id,
                            "prompt_type": prompt_type,
                            "prompt_version": prompt_version,
                            **meta,
                            "finish_reason": result["finish_reason"],
                            "response_text": result["response_text"],
                            "timestamp_utc": timestamp
                        })

                    # 3. Logge Fehler strikt nach Vorgabe
                    if result["status"] == "error":
                        append_to_csv(ERROR_LOG_PATH, error_fields, {
                            "response_id": response_id,
                            "vignette_id": vignette_id,
                            "prompt_type": prompt_type,
                            "model_requested": model_cfg["model_id"],
                            "run_id": run_id,
                            "reason_code": result["reason_code"],
                            "error_message": result["error_message"],
                            "timestamp_utc": timestamp
                        })

                    time.sleep(2.0)  # Kurze Pause zur API-Schonung

    print(f"Pipeline-Durchlauf abgeschlossen ({n_done} Calls). Dateien liegen in '06_ratings/raw/Pilot2/'.")


if __name__ == "__main__":
    run_pipeline()
