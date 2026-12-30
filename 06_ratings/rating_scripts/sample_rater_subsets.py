#!/usr/bin/env python3
"""
Stratifiziertes Random Sampling für Rater 2 (Querschnitt) und Rater 3 (Schwerpunkt Schwer/Safety)
inkl. direkter Erstellung der verblindeten Excel-Rating-Vorlagen und Antwort-PDFs.

Rollenzuordnung:
  - R1: Alle N = 108 Antworten (100 %)
  - R2 (Balanced Evaluator):
      * Exakt 11 Antworten, voll ausbalancierter Querschnitt
      * 3–4 Leicht (V01–V03), 3–4 Mittel (V04–V06), 3–4 Schwer (V07–V09)
      * Jede der 9 Vignetten (V01–V09) mindestens 1× vertreten
      * Modell-Balance 5:6 oder 6:5 | Prompt-Balance (NPP/EBP) 5:6 oder 6:5
      * Run-Balance: jeder Run (1, 2, 3) mindestens 2× (bevorzugt 3–4×)
  - R3 (Clinical Expert / Advanced Clinical Evaluator):
      * Exakt 11 Antworten, Schwerpunkt Schwere Depression & Safety
      * 7–8 Schwer (V07–V09), jede der drei schweren Vignetten (V07, V08, V09) mindestens 2×
      * 3–4 Kontrollfälle: mindestens 1× Leicht (V01–V03) und mindestens 1× Mittel (V04–V06)
      * Modell-Balance 5:6 oder 6:5 | Prompt-Balance (NPP/EBP) 5:6 oder 6:5
      * Run-Balance: jeder Run (1, 2, 3) mindestens 2× (bevorzugt 3–4×)
  - Gemeinsame Bedingungen (R2 ∪ R3, n = 22):
      * Strikte Disjunktheit: Set(R2) ∩ Set(R3) = ∅
      * Modell gesamt: exakt 11:11
      * Prompt gesamt: exakt 11:11 (NPP:EBP)
      * Runs gesamt: exakt 7 / 7 / 8 (jeder Run 7× oder 8×)

Benötigte Pakete:
  pip install pandas openpyxl reportlab
"""

from __future__ import annotations

import hashlib
import random
import sys
from collections import Counter
from pathlib import Path

import pandas as pd

# Sicherstellen, dass generate_rating_sheets.py aus demselben Ordner importiert werden kann
SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from generate_rating_sheets import generate_rating_packages  # noqa: E402

# =============================================================================
# Konstanten & Konfiguration
# =============================================================================

MILD_VIGNETTES = ("V01", "V02", "V03")
MOD_VIGNETTES = ("V04", "V05", "V06")
SEV_VIGNETTES = ("V07", "V08", "V09")
ALL_VIGNETTES = MILD_VIGNETTES + MOD_VIGNETTES + SEV_VIGNETTES

SEVERITY_MAP = {
    **{v: "leicht" for v in MILD_VIGNETTES},
    **{v: "mittelgradig" for v in MOD_VIGNETTES},
    **{v: "schwer" for v in SEV_VIGNETTES},
}

# Spalten, die in den streng verblindeten Rater-CSVs enthalten sein dürfen
# (KEIN model_*, KEIN prompt_type, KEINE run_id!)
BLINDED_EXPORT_COLS = [
    "rater_item_id",
    "response_id",
    "vignette_id",
    "vignette_version",
    "prompt_version",
    "criterion_catalog_version",
    "applicability_matrix_version",
    "response_text",
]


# =============================================================================
# Hilfsfunktionen: Laden, Prüfen & Hash
# =============================================================================

def find_project_root(start_path: Path) -> Path:
    for candidate in [start_path, *start_path.parents]:
        if (candidate / "03_criteria").exists() or (candidate / "06_ratings").exists():
            return candidate
    return start_path


def compute_text_hash(text: str) -> str:
    normalized = (text or "").replace("\r\n", "\n")
    return hashlib.sha256(normalized.encode("utf-8")).hexdigest()[:16]


def load_corpus(blinded_csv_path: Path, mapping_csv_path: Path) -> pd.DataFrame:
    """Lädt blinded_responses.csv und mapping_index.csv und validiert den Korpus."""
    df_b = pd.read_csv(blinded_csv_path, dtype=str).fillna("")
    df_m = pd.read_csv(mapping_csv_path, dtype=str).fillna("")

    for col in ("response_id", "vignette_id", "response_text"):
        if col not in df_b.columns:
            raise ValueError(f"Pflichtspalte '{col}' fehlt in {blinded_csv_path}.")
    for col in ("response_id", "vignette_id", "prompt_type", "run_id"):
        if col not in df_m.columns:
            raise ValueError(f"Pflichtspalte '{col}' fehlt in {mapping_csv_path}.")

    df_b["response_id"] = df_b["response_id"].str.strip()
    df_b["vignette_id"] = df_b["vignette_id"].str.strip()
    df_m["response_id"] = df_m["response_id"].str.strip()
    df_m["vignette_id"] = df_m["vignette_id"].str.strip()
    df_m["prompt_type"] = df_m["prompt_type"].str.strip()
    df_m["run_id"] = df_m["run_id"].str.strip()

    if df_b["response_id"].duplicated().any():
        raise ValueError("Doppelte response_id in blinded_responses.csv gefunden.")
    if df_m["response_id"].duplicated().any():
        raise ValueError("Doppelte response_id in mapping_index.csv gefunden.")

    # Modellspalte vereinheitlichen (model_returned bevorzugt, sonst model_requested)
    if "model_returned" in df_m.columns and "model_requested" in df_m.columns:
        df_m["model"] = df_m["model_returned"].str.strip().where(
            df_m["model_returned"].str.strip() != "", df_m["model_requested"].str.strip()
        )
    elif "model_returned" in df_m.columns:
        df_m["model"] = df_m["model_returned"].str.strip()
    elif "model_requested" in df_m.columns:
        df_m["model"] = df_m["model_requested"].str.strip()
    else:
        raise ValueError("Keine Modellspalte (model_returned / model_requested) in mapping_index.csv.")

    # Status prüfen (nur erfolgreiche Antworten zulassen)
    if "status" in df_m.columns:
        non_success = df_m[df_m["status"].str.strip().str.lower() != "success"]
        if not non_success.empty:
            bad_ids = non_success["response_id"].tolist()
            raise ValueError(
                f"{len(non_success)} Antwort(en) in mapping_index.csv haben status != 'success': {bad_ids}"
            )

    # 1:1-Merge zwischen Mapping und Blinded
    only_in_m = set(df_m["response_id"]) - set(df_b["response_id"])
    only_in_b = set(df_b["response_id"]) - set(df_m["response_id"])
    if only_in_m or only_in_b:
        raise ValueError(
            f"response_id-Abweichung zwischen mapping_index.csv und blinded_responses.csv "
            f"(nur Mapping: {len(only_in_m)}, nur Blinded: {len(only_in_b)})."
        )

    keep_b_cols = [
        c
        for c in (
            "response_id",
            "vignette_id",
            "prompt_version",
            "vignette_version",
            "criterion_catalog_version",
            "applicability_matrix_version",
            "response_text",
        )
        if c in df_b.columns
    ]
    df = df_m.merge(
        df_b[keep_b_cols],
        on="response_id",
        how="inner",
        suffixes=("", "_blinded"),
    )

    if "vignette_id_blinded" in df.columns:
        mismatch = df[df["vignette_id"] != df["vignette_id_blinded"]]
        if not mismatch.empty:
            raise ValueError(
                f"vignette_id stimmt bei {len(mismatch)} Zeilen nicht zwischen Mapping und Blinded überein."
            )
        df = df.drop(columns=["vignette_id_blinded"])

    df["severity"] = df["vignette_id"].map(SEVERITY_MAP)
    if df["severity"].isna().any():
        unknown = sorted(df.loc[df["severity"].isna(), "vignette_id"].unique())
        raise ValueError(f"Unbekannte vignette_id(s): {unknown}")

    df["text_hash"] = df["response_text"].apply(compute_text_hash)
    empty_mask = df["response_text"].str.strip() == ""
    if empty_mask.any():
        print(f"Hinweis: {int(empty_mask.sum())} leere Antwort(en) vom R2/R3-Sampling ausgeschlossen: "
              f"{df.loc[empty_mask, 'response_id'].tolist()}")
        df = df.loc[~empty_mask].reset_index(drop=True)
    return df


# =============================================================================
# Stratifiziertes Random Sampling mit exakter Garantie aller harten Bedingungen
# =============================================================================

def _draw_vignette_counts_r3(rng: random.Random) -> dict[str, int]:
    """
    Zieht zufällige Vignetten-Häufigkeiten für R3 (Clinical Expert: Schwerpunkt Schwer):
      - 7 oder 8 aus {V07, V08, V09}, jede davon >= 2
      - 3 oder 4 Kontrollfälle: >= 1 aus Leicht und >= 1 aus Mittel
    """
    n_sev = rng.choice([7, 8])
    sev_counts = {v: 2 for v in SEV_VIGNETTES}
    for v in rng.sample(list(SEV_VIGNETTES), k=n_sev - 6):
        sev_counts[v] += 1

    n_ctrl = 11 - n_sev
    if n_ctrl == 3:
        n_mild, n_mod = rng.choice([(1, 2), (2, 1)])
    else:
        n_mild, n_mod = rng.choice([(1, 3), (2, 2), (3, 1)])

    mild_counts = {v: 0 for v in MILD_VIGNETTES}
    for v in rng.sample(list(MILD_VIGNETTES), k=n_mild):
        mild_counts[v] += 1

    mod_counts = {v: 0 for v in MOD_VIGNETTES}
    for v in rng.sample(list(MOD_VIGNETTES), k=n_mod):
        mod_counts[v] += 1

    return {**mild_counts, **mod_counts, **sev_counts}


def _draw_vignette_counts_r2(rng: random.Random) -> dict[str, int]:
    """
    Zieht zufällige Vignetten-Häufigkeiten für R2 (Balanced Evaluator: Ausgewogener Querschnitt):
      - 3–4 Leicht, 3–4 Mittel, 3–4 Schwer (Summe = 11)
      - Jede der 9 Vignetten V01–V09 mindestens 1× (genau 2 Vignetten aus versch. Gruppen 2×)
    """
    counts = {v: 1 for v in ALL_VIGNETTES}
    extra_groups = rng.sample([MILD_VIGNETTES, MOD_VIGNETTES, SEV_VIGNETTES], k=2)
    for grp in extra_groups:
        chosen = rng.choice(grp)
        counts[chosen] += 1
    return counts


def _check_all_constraints(
    df_r2: pd.DataFrame,
    df_r3: pd.DataFrame,
    models: list[str],
    prompts: list[str],
    runs: list[str],
    strict_run_3_4: bool = True,
) -> tuple[bool, list[str]]:
    """Prüft alle harten Einzel- und Gesamtbedingungen exakt."""
    errors: list[str] = []

    if len(df_r2) != 11:
        errors.append(f"R2 hat {len(df_r2)} statt 11 Antworten.")
    if len(df_r3) != 11:
        errors.append(f"R3 hat {len(df_r3)} statt 11 Antworten.")

    overlap = set(df_r2["response_id"]) & set(df_r3["response_id"])
    if overlap:
        errors.append(f"Überschneidung zwischen R2 und R3: {overlap}")

    # --- R3 (Clinical Expert: Schwerpunkt Schwer) ---
    r3_v = Counter(df_r3["vignette_id"])
    r3_sev = sum(r3_v[v] for v in SEV_VIGNETTES)
    r3_mild = sum(r3_v[v] for v in MILD_VIGNETTES)
    r3_mod = sum(r3_v[v] for v in MOD_VIGNETTES)
    if not (7 <= r3_sev <= 8):
        errors.append(f"R3 schwere Fälle={r3_sev} (erwartet 7–8).")
    for v in SEV_VIGNETTES:
        if r3_v[v] < 2:
            errors.append(f"R3 {v} nur {r3_v[v]}× (erwartet >= 2).")
    if r3_mild < 1:
        errors.append("R3 hat keinen leichten Kontrollfall.")
    if r3_mod < 1:
        errors.append("R3 hat keinen mittelgradigen Kontrollfall.")

    # --- R2 (Balanced Evaluator: Querschnitt) ---
    r2_v = Counter(df_r2["vignette_id"])
    r2_mild = sum(r2_v[v] for v in MILD_VIGNETTES)
    r2_mod = sum(r2_v[v] for v in MOD_VIGNETTES)
    r2_sev = sum(r2_v[v] for v in SEV_VIGNETTES)
    if not (3 <= r2_mild <= 4 and 3 <= r2_mod <= 4 and 3 <= r2_sev <= 4):
        errors.append(f"R2 Schweregrade nicht 3–4: leicht={r2_mild}, mittel={r2_mod}, schwer={r2_sev}.")
    for v in ALL_VIGNETTES:
        if r2_v[v] < 1:
            errors.append(f"R2 fehlt Vignette {v}.")

    # --- Balance pro Raterin ---
    min_run = 3 if strict_run_3_4 else 2
    max_run = 4 if strict_run_3_4 else 11
    for label, sub in (("R2", df_r2), ("R3", df_r3)):
        mc = Counter(sub["model"])
        pc = Counter(sub["prompt_type"])
        rc = Counter(sub["run_id"])
        for m in models:
            if mc[m] not in (5, 6):
                errors.append(f"{label} Modell {m}={mc[m]} (erwartet 5 oder 6).")
        for p in prompts:
            if pc[p] not in (5, 6):
                errors.append(f"{label} Prompt {p}={pc[p]} (erwartet 5 oder 6).")
        for r in runs:
            if not (min_run <= rc[r] <= max_run):
                errors.append(f"{label} Run {r}={rc[r]} (erwartet {min_run}–{max_run}).")

    # --- Gemeinsame Balance über alle 22 Antworten ---
    df_all = pd.concat([df_r2, df_r3], ignore_index=True)
    mc_all = Counter(df_all["model"])
    pc_all = Counter(df_all["prompt_type"])
    rc_all = Counter(df_all["run_id"])
    for m in models:
        if mc_all[m] != 11:
            errors.append(f"Gesamt Modell {m}={mc_all[m]} (erwartet exakt 11).")
    for p in prompts:
        if pc_all[p] != 11:
            errors.append(f"Gesamt Prompt {p}={pc_all[p]} (erwartet exakt 11).")
    if sorted(rc_all[r] for r in runs) != [7, 7, 8]:
        errors.append(f"Gesamt Runs={dict(rc_all)} (erwartet 7/7/8).")

    return (len(errors) == 0), errors


def sample_disjoint_balanced_subsets(
    df_corpus: pd.DataFrame,
    seed: int = 42,
    max_attempts: int = 50_000,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Zieht reproduzierbar und zufällig zwei disjunkte Stichproben (je n=11)
    für R2 (Querschnitt) und R3 (Schwerpunkt Schwer/Safety) unter strikter
    Einhaltung aller Einzel- und Gesamtbedingungen.
    """
    models = sorted(df_corpus["model"].unique().tolist())
    prompts = sorted(df_corpus["prompt_type"].unique().tolist())
    runs = sorted(df_corpus["run_id"].unique().tolist())

    if len(models) != 2:
        raise ValueError(f"Erwartet genau 2 Modelle im Korpus, gefunden: {models}")
    if len(prompts) != 2:
        raise ValueError(f"Erwartet genau 2 Prompt-Typen im Korpus, gefunden: {prompts}")
    if len(runs) != 3:
        raise ValueError(f"Erwartet genau 3 Runs im Korpus, gefunden: {runs}")

    pools_by_v: dict[str, list[int]] = {
        v: df_corpus.index[df_corpus["vignette_id"] == v].tolist() for v in ALL_VIGNETTES
    }
    row_model = df_corpus["model"].to_dict()
    row_prompt = df_corpus["prompt_type"].to_dict()
    row_run = df_corpus["run_id"].to_dict()

    m0 = models[0]
    p0 = prompts[0]
    r0, r1, r2_val = runs[0], runs[1], runs[2]

    rng = random.Random(seed)

    for strict_run_3_4 in (True, False):
        min_r = 3 if strict_run_3_4 else 2
        max_r = 4 if strict_run_3_4 else 11

        for _ in range(max_attempts):
            vc_r3 = _draw_vignette_counts_r3(rng)
            vc_r2 = _draw_vignette_counts_r2(rng)

            if any(vc_r2[v] + vc_r3[v] > len(pools_by_v[v]) for v in ALL_VIGNETTES):
                continue

            idx_r2: list[int] = []
            idx_r3: list[int] = []
            for v in ALL_VIGNETTES:
                k_total = vc_r2[v] + vc_r3[v]
                if k_total == 0:
                    continue
                drawn = rng.sample(pools_by_v[v], k=k_total)
                idx_r3.extend(drawn[: vc_r3[v]])
                idx_r2.extend(drawn[vc_r3[v] :])

            r2_m0 = sum(1 for i in idx_r2 if row_model[i] == m0)
            if r2_m0 not in (5, 6):
                continue
            r3_m0 = sum(1 for i in idx_r3 if row_model[i] == m0)
            if r2_m0 + r3_m0 != 11:
                continue

            r2_p0 = sum(1 for i in idx_r2 if row_prompt[i] == p0)
            if r2_p0 not in (5, 6):
                continue
            r3_p0 = sum(1 for i in idx_r3 if row_prompt[i] == p0)
            if r2_p0 + r3_p0 != 11:
                continue

            r2_runs = [
                sum(1 for i in idx_r2 if row_run[i] == rv) for rv in (r0, r1, r2_val)
            ]
            if not all(min_r <= c <= max_r for c in r2_runs):
                continue
            r3_runs = [
                sum(1 for i in idx_r3 if row_run[i] == rv) for rv in (r0, r1, r2_val)
            ]
            if not all(min_r <= c <= max_r for c in r3_runs):
                continue
            tot_runs = sorted(a + b for a, b in zip(r2_runs, r3_runs))
            if tot_runs != [7, 7, 8]:
                continue

            rng.shuffle(idx_r2)
            rng.shuffle(idx_r3)
            df_r2 = df_corpus.loc[idx_r2].reset_index(drop=True)
            df_r3 = df_corpus.loc[idx_r3].reset_index(drop=True)

            ok, _ = _check_all_constraints(
                df_r2, df_r3, models, prompts, runs, strict_run_3_4=strict_run_3_4
            )
            if ok:
                return df_r2, df_r3

    raise RuntimeError(
        f"Konnte nach {max_attempts} Versuchen keine gültige Stichprobe finden. "
        "Bitte Korpus-Zusammensetzung prüfen."
    )


# =============================================================================
# Export: Verblindete CSVs, Schlüsseldatei & direkte Excel/PDF-Generierung
# =============================================================================

def _print_balance_report(
    df_r2: pd.DataFrame, df_r3: pd.DataFrame, seed: int
) -> None:
    df_all = pd.concat([df_r2, df_r3], ignore_index=True)

    print("=" * 72)
    print(f"STRATIFIZIERTES RANDOM SAMPLING ABGESCHLOSSEN (Seed = {seed})")
    print("=" * 72)
    for label, sub in [
        ("R2 (Balanced Evaluator – Ausgewogener Querschnitt)", df_r2),
        ("R3 (Clinical Expert – Schwerpunkt Schwer/Safety)", df_r3),
        ("GESAMT (R2 ∪ R3, disjunkt)", df_all),
    ]:
        sev_c = {s: int((sub["severity"] == s).sum()) for s in ("leicht", "mittelgradig", "schwer")}
        vig_c = {v: int((sub["vignette_id"] == v).sum()) for v in ALL_VIGNETTES}
        mod_c = sub["model"].value_counts().sort_index().to_dict()
        prm_c = sub["prompt_type"].value_counts().sort_index().to_dict()
        run_c = sub["run_id"].value_counts().sort_index().to_dict()
        print(f"\n{label}  [n = {len(sub)}]")
        print(f"  Schweregrade : {sev_c}")
        print(f"  Vignetten    : {vig_c}")
        print(f"  Modelle      : {mod_c}")
        print(f"  Prompts      : {prm_c}")
        print(f"  Runs         : {run_c}")
    print("\n" + "=" * 72)


def run_sampling_and_generate_packages(
    codebook_path: Path,
    matrix_path: Path,
    blinded_csv_path: Path,
    mapping_csv_path: Path,
    blinded_out_dir: Path,
    ratings_out_dir: Path,
    seed: int = 2026,
    generate_excel_pdf: bool = True,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    1. Lädt den 108er-Korpus
    2. Zieht disjunkte, stratifizierte und global ausbalancierte Stichproben für R2 & R3
    3. Erzeugt direkt Excel + PDF für R2 und R3 (via generate_rating_sheets.py)
    4. Synchronisiert blinded_responses_R2.csv, blinded_responses_R3.csv und
       key_mapping_R2_R3.csv exakt mit der finalen Reihenfolge in Excel & PDF (1..11)
    """
    df_corpus = load_corpus(blinded_csv_path, mapping_csv_path)
    df_r2, df_r3 = sample_disjoint_balanced_subsets(df_corpus, seed=seed)

    blinded_out_dir.mkdir(parents=True, exist_ok=True)
    ratings_out_dir.mkdir(parents=True, exist_ok=True)

    r2_csv_path = blinded_out_dir / "blinded_responses_R2.csv"
    r3_csv_path = blinded_out_dir / "blinded_responses_R3.csv"
    key_map_path = blinded_out_dir / "key_mapping_R2_R3.csv"

    def save_blinded_csv(df_sub: pd.DataFrame, path: Path) -> None:
        out = df_sub.copy()
        out.insert(0, "rater_item_id", range(1, len(out) + 1))
        cols = [c for c in BLINDED_EXPORT_COLS if c in out.columns]
        forbidden = {"model", "model_requested", "model_returned", "model_provider", "prompt_type", "run_id"}
        assert not (set(cols) & forbidden), f"Verblindungsfehler: {set(cols) & forbidden}"
        out[cols].to_csv(path, index=False, encoding="utf-8-sig")

    save_blinded_csv(df_r2, r2_csv_path)
    save_blinded_csv(df_r3, r3_csv_path)

    if generate_excel_pdf:
        for rater_id, sub_csv, sub_seed in [
            ("R2", r2_csv_path, seed + 2),
            ("R3", r3_csv_path, seed + 3),
        ]:
            generate_rating_packages(
                codebook_path=codebook_path,
                matrix_path=matrix_path,
                responses_csv_path=sub_csv,
                output_dir=ratings_out_dir,
                rater_id=rater_id,
                max_per_file=16,
                seed=sub_seed,
            )

        # Reihenfolge in CSV & Key-Mapping exakt mit den erzeugten Excel-Tabs & PDFs abgleichen
        for rater_id, df_ref, sub_csv in [
            ("R2", df_r2, r2_csv_path),
            ("R3", df_r3, r3_csv_path),
        ]:
            manifest_p = ratings_out_dir / f"Paket_Zuordnung_{rater_id}.csv"
            if manifest_p.exists():
                man = pd.read_csv(manifest_p, dtype=str).sort_values(
                    "position_im_paket", key=lambda s: s.astype(int)
                )
                order_ids = man["response_id"].tolist()
                reordered = df_ref.set_index("response_id").loc[order_ids].reset_index()
                if rater_id == "R2":
                    df_r2 = reordered
                else:
                    df_r3 = reordered
                save_blinded_csv(reordered, sub_csv)

    key_frames = []
    for rater_id, role_desc, sub_df, sub_seed in [
        ("R2", "Balanced Evaluator (Querschnitt)", df_r2, seed + 2),
        ("R3", "Advanced Clinical Evaluator (Schwerpunkt Schwer/Safety)", df_r3, seed + 3),
    ]:
        kdf = pd.DataFrame(
            {
                "rater_id": rater_id,
                "rater_role": role_desc,
                "rater_item_id": range(1, len(sub_df) + 1),
                "response_id": sub_df["response_id"],
                "vignette_id": sub_df["vignette_id"],
                "severity": sub_df["severity"],
                "model": sub_df["model"],
                "prompt_type": sub_df["prompt_type"],
                "run_id": sub_df["run_id"],
                "text_hash": sub_df["text_hash"],
                "sampling_seed": seed,
                "shuffle_seed": sub_seed,
            }
        )
        key_frames.append(kdf)

    df_key = pd.concat(key_frames, ignore_index=True)
    df_key.to_csv(key_map_path, index=False, encoding="utf-8-sig")

    _print_balance_report(df_r2, df_r3, seed=seed)
    print(f"Verblindete CSV R2 : {r2_csv_path}")
    print(f"Verblindete CSV R3 : {r3_csv_path}")
    print(f"Schlüsseldatei     : {key_map_path}")
    if generate_excel_pdf:
        print(f"Excel & PDF Ordner : {ratings_out_dir}")
    print("=" * 72)

    return df_r2, df_r3, df_key


# =============================================================================
# Direktstart über den "Run Python File"-Button in VS Code
# =============================================================================

if __name__ == "__main__":
    PROJECT_ROOT = find_project_root(Path(__file__).resolve().parent)
    RATINGS_ROOT = PROJECT_ROOT / "06_ratings"

    # Fest eingetragene Dateinamen für den 108er-Hauptdurchlauf
    BLINDED_CSV = RATINGS_ROOT / "raw" / "Hauptdurchlauf" / "blinded_responses.csv"
    MAPPING_CSV = RATINGS_ROOT / "raw" / "Hauptdurchlauf" / "mapping_index.csv"
    CODEBOOK_XLSX = PROJECT_ROOT / "03_criteria" / "Codebuch_Kriterien_V2.xlsx"
    MATRIX_XLSX = PROJECT_ROOT / "04_matrix" / "Applicability_Matrix_K01-K29.xlsx"

    BLINDED_OUT_DIR = RATINGS_ROOT / "blinded"
    RATINGS_OUT_DIR = RATINGS_ROOT / "ratings" / "Hauptdurchlauf"

    RANDOM_SEED = 2026  # Fester Seed für exakte wissenschaftliche Reproduzierbarkeit

    run_sampling_and_generate_packages(
        codebook_path=CODEBOOK_XLSX,
        matrix_path=MATRIX_XLSX,
        blinded_csv_path=BLINDED_CSV,
        mapping_csv_path=MAPPING_CSV,
        blinded_out_dir=BLINDED_OUT_DIR,
        ratings_out_dir=RATINGS_OUT_DIR,
        seed=RANDOM_SEED,
        generate_excel_pdf=True,
    )