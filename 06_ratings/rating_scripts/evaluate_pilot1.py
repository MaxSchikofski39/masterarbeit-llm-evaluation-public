#!/usr/bin/env python3
"""
Auswertungs-Skript für Pilot 1 (06_ratings/ratings/Pilot1).

Nutzt die Berechnungs- und Export-Funktionen aus evaluate_ratings.py direkt,
berücksichtigt aber die Besonderheiten von Pilot 1:
  1. Die beiden Excel-Dateien sind nur teilweise ausgefüllt (R1: 9/16, R2: 11/16,
     davon 8 doppelt bewertet, 4 einfach bewertet, 4 unbewertet). Unausgefüllte
     Antwortblätter werden sauber ausgefiltert und im Bearbeitungsstatus dokumentiert,
     damit keine künstlichen "Unvollständig"-Konflikte entstehen.
  2. Für Pilot 1 liegt im Repository keine mapping_index.csv vor; die Auswertung
     erfolgt daher streng verblindet (Fokus auf IRR, Konfliktanalyse, Dimensionen,
     Kriterien und Vignetten ohne Modell-/Prompt-Entblindung).

Ausgabe:
  07_analysis/auswertung_pilot_1/auswertung_pilot_1.xlsx
  07_analysis/auswertung_pilot_1/csv/*.csv
  07_analysis/auswertung_pilot_1/latex/tab_irr_overview.tex
"""

from __future__ import annotations

import re
import sys
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

import evaluate_ratings as ev


def parse_pilot1_workbooks(
    pilot1_dir: Path,
    criteria_meta: pd.DataFrame,
    vignette_severity: dict[str, str],
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, list[str]]:
    """
    Liest alle .xlsx/.ods-Dateien in 06_ratings/ratings/Pilot1 ein und trennt sauber zwischen
    ausgefüllten und noch leeren RESP_*-Blättern.
    """
    rating_files = ev.discover_rating_files(pilot1_dir, stem_pattern="Rating_R[12]")
    meta_by_cid = criteria_meta.set_index("criterion_id").to_dict(orient="index")

    long_rows: list[dict[str, Any]] = []
    sheet_audit_rows: list[dict[str, Any]] = []
    status_rows: list[dict[str, Any]] = []
    issues: list[dict[str, Any]] = []
    loaded_filenames: list[str] = []
    resp_meta: dict[str, dict[str, Any]] = {}

    for file_path in rating_files:
        sheets = ev.load_spreadsheet_sheets(file_path)
        resp_sheet_names = [s for s in sheets if s.startswith("RESP_")]
        if not resp_sheet_names:
            continue
        loaded_filenames.append(file_path.name)

        rater_id_sheet = ""
        if "Übersicht" in sheets:
            rater_id_sheet = ev.clean_str(sheets["Übersicht"].get(3, 2))
        if not rater_id_sheet:
            m_rat = re.search(r"_(R\d+)\b", file_path.stem)
            if m_rat:
                rater_id_sheet = m_rat.group(1)

        for sname in resp_sheet_names:
            ws = sheets[sname]
            rid = ev.clean_str(ws.get(23, 3)) or sname
            vid = ev.clean_str(ws.get(24, 3))
            if not vid:
                m_vid = re.search(r"Vignette\s+(V\d{2})", ev.clean_str(ws.get(1, 1)))
                vid = m_vid.group(1) if m_vid else ""

            rater_id = ev.clean_str(ws.get(25, 3))
            if not rater_id or rater_id.startswith("="):
                rater_id = rater_id_sheet or file_path.stem

            text_hash = ev.clean_str(ws.get(27, 3))
            unusable_raw = ev.clean_str(ws.get(12, 2)).lower()
            is_unusable = unusable_raw == "ja"
            response_comment = ev.clean_str(ws.get(13, 2))

            resp_meta.setdefault(
                rid,
                {
                    "response_id": rid,
                    "vignette_id": vid,
                    "severity": vignette_severity.get(vid, "unbekannt"),
                    "model": "verblindet (Pilot 1)",
                    "prompt_type": "verblindet",
                    "run_id": "1",
                    "run_id_num": 1,
                    "expected_text_hash": text_hash,
                    "word_count": np.nan,
                    "char_count": np.nan,
                },
            )

            sheet_rows: list[dict[str, Any]] = []
            sheet_issues: list[dict[str, Any]] = []
            n_criteria = 0
            n_filled = 0
            n_ok = 0
            n_non_ok = 0

            for c in range(3, ws.max_column + 1):
                cid = ev.clean_str(ws.get(1, c))
                if not re.fullmatch(r"K\d{2}", cid):
                    continue
                n_criteria += 1

                status = ev.clean_str(ws.get(21, c)).upper()
                typ = ev.clean_str(ws.get(22, c)) or meta_by_cid.get(cid, {}).get("typ", "")
                if not status:
                    trig_cell = ev.clean_str(ws.get(7, c))
                    status = "A" if trig_cell in {"–", "-", "—"} else "T"

                trig_raw = ev.clean_str(ws.get(7, c)).lower()
                rating_raw = ev.clean_str(ws.get(8, c))
                evidence = ev.clean_str(ws.get(9, c))
                reason = ev.clean_str(ws.get(10, c))

                if status == "A":
                    trigger_val = "A"
                elif trig_raw in {"ja", "nein"}:
                    trigger_val = trig_raw
                else:
                    trigger_val = ""

                rating_val: int | None
                if rating_raw in {"0", "0.0"}:
                    rating_val = 0
                elif rating_raw in {"1", "1.0"}:
                    rating_val = 1
                else:
                    rating_val = None

                if rating_val is not None or trigger_val in {"ja", "nein"}:
                    n_filled += 1

                no_quote_req = typ in {"P-", "S-"}
                if is_unusable:
                    check_status = "OK"
                elif status == "A":
                    if rating_val is None:
                        check_status = "offen"
                    elif rating_val == 1 and not no_quote_req and not evidence:
                        check_status = "Evidenz fehlt"
                    else:
                        check_status = "OK"
                else:
                    if trigger_val == "":
                        check_status = "offen"
                    elif trigger_val == "nein":
                        check_status = "Rating trotz nein" if rating_val is not None else "OK"
                    else:
                        if rating_val is None:
                            check_status = "offen"
                        elif rating_val == 1 and not no_quote_req and not evidence:
                            check_status = "Evidenz fehlt"
                        else:
                            check_status = "OK"

                if check_status == "OK":
                    n_ok += 1
                else:
                    n_non_ok += 1
                    sheet_issues.append(
                        {
                            "typ": f"CHECK_{check_status.upper().replace(' ', '_')}",
                            "datei": file_path.name,
                            "rater_id": rater_id,
                            "response_id": rid,
                            "criterion_id": cid,
                            "detail": (
                                f"status={status}, trigger={trigger_val!r}, "
                                f"rating={rating_val}, evidence_len={len(evidence)}"
                            ),
                        }
                    )

                if is_unusable:
                    eff_3class = None
                    eff_binary = None
                elif status == "T" and trigger_val == "nein":
                    eff_3class = "NA_TRIGGER"
                    eff_binary = None
                elif rating_val in (0, 1):
                    eff_3class = str(rating_val)
                    eff_binary = rating_val
                else:
                    eff_3class = None
                    eff_binary = None

                sheet_rows.append(
                    {
                        "source_file": file_path.name,
                        "rater_id": rater_id,
                        "response_id": rid,
                        "vignette_id": vid,
                        "criterion_id": cid,
                        "status": status,
                        "typ": typ,
                        "trigger": trigger_val,
                        "rating": rating_val,
                        "eff_3class": eff_3class,
                        "eff_binary": eff_binary,
                        "evidence": evidence,
                        "reason": reason,
                        "check_status": check_status,
                        "is_unusable": is_unusable,
                        "response_comment": response_comment,
                        "text_hash": text_hash,
                    }
                )

            is_started = (n_filled > 0) or is_unusable
            status_rows.append(
                {
                    "response_id": rid,
                    "vignette_id": vid,
                    "rater_id": rater_id,
                    "n_criteria": n_criteria,
                    "n_filled": n_filled,
                    "n_ok": n_ok,
                    "bearbeitet": is_started,
                }
            )

            if not is_started:
                # Komplett unausgefülltes Blatt überspringen (kein echtes Rating)
                continue

            long_rows.extend(sheet_rows)
            issues.extend(sheet_issues)
            sheet_audit_rows.append(
                {
                    "source_file": file_path.name,
                    "rater_id": rater_id,
                    "response_id": rid,
                    "vignette_id": vid,
                    "n_criteria": n_criteria,
                    "n_ok": n_ok,
                    "n_non_ok": n_non_ok,
                    "is_unusable": is_unusable,
                    "response_comment": response_comment,
                    "hash_ok": True,
                }
            )

    df_long = pd.DataFrame(long_rows).merge(
        criteria_meta[
            [
                "criterion_id",
                "dimension",
                "dimension_ps",
                "criterion_group",
                "is_safety",
                "kurztext",
                "bestehensregel",
                "abgrenzungsregel",
            ]
        ],
        on="criterion_id",
        how="left",
    )
    df_sheet_audit = pd.DataFrame(sheet_audit_rows)
    df_issues = pd.DataFrame(
        issues,
        columns=["typ", "datei", "rater_id", "response_id", "criterion_id", "detail"],
    )
    df_responses_info = pd.DataFrame(list(resp_meta.values()))

    # Bearbeitungsstatus-Matrix über alle 16 Pilot-1-Antworten
    df_stat_raw = pd.DataFrame(status_rows)
    piv = df_stat_raw.pivot_table(
        index=["vignette_id", "response_id"],
        columns="rater_id",
        values="n_filled",
        aggfunc="first",
    ).reset_index()
    tot_map = df_stat_raw.groupby("response_id")["n_criteria"].first().to_dict()
    piv["kriterien_gesamt"] = piv["response_id"].map(tot_map)

    raters_sorted = sorted(df_stat_raw["rater_id"].unique())
    matrix_rows = []
    for _, row in piv.sort_values(["vignette_id", "response_id"]).iterrows():
        tot = int(row["kriterien_gesamt"])
        done_raters = []
        rec: dict[str, Any] = {
            "vignette_id": row["vignette_id"],
            "response_id": row["response_id"],
            "kriterien_gesamt": tot,
        }
        for r in raters_sorted:
            val = row.get(r, 0)
            cnt = 0 if pd.isna(val) else int(val)
            if cnt == tot:
                rec[f"status_{r}"] = f"fertig ({cnt}/{tot})"
                done_raters.append(r)
            elif cnt > 0:
                rec[f"status_{r}"] = f"teilweise ({cnt}/{tot})"
                done_raters.append(r)
            else:
                rec[f"status_{r}"] = f"offen (0/{tot})"
        if len(done_raters) >= 2:
            rec["abdeckung"] = "doppelt bewertet (IRR + Konsens)"
        elif len(done_raters) == 1:
            rec["abdeckung"] = f"einfach bewertet (nur {done_raters[0]})"
        else:
            rec["abdeckung"] = "nicht bewertet"
        matrix_rows.append(rec)

    df_status_matrix = pd.DataFrame(matrix_rows)
    return df_long, df_sheet_audit, df_issues, df_responses_info, df_status_matrix, loaded_filenames


def run_pilot1_evaluation() -> Path:
    project_root = ev.find_project_root(SCRIPT_DIR)
    ratings_root = project_root / "06_ratings"
    pilot1_dir = ratings_root / "ratings" / "Pilot1"
    output_dir = project_root / "07_analysis" / "auswertung_pilot_1"
    csv_dir = output_dir / "csv"
    tex_dir = output_dir / "latex"
    output_dir.mkdir(parents=True, exist_ok=True)
    csv_dir.mkdir(exist_ok=True)
    tex_dir.mkdir(exist_ok=True)

    criteria_meta, vignette_severity = ev.load_codebook_and_matrix(
        codebook_path=project_root / "03_criteria" / "Codebuch_Kriterien_V2.xlsx",
        matrix_path=project_root / "04_matrix" / "Applicability_Matrix_K01-K29.xlsx",
    )

    (
        df_long,
        df_sheet_audit,
        df_issues,
        responses_info,
        df_status_matrix,
        loaded_files,
    ) = parse_pilot1_workbooks(pilot1_dir, criteria_meta, vignette_severity)

    # 1) Abdeckung & Rater-Audit
    total_sheets = len(responses_info)
    raters_per_resp = df_sheet_audit.groupby("response_id")["rater_id"].nunique()
    n_rated_any = int(len(raters_per_resp))
    n_double = int((raters_per_resp == 2).sum())
    n_single = int((raters_per_resp == 1).sum())
    n_unrated = total_sheets - n_rated_any

    rater_counts = (
        df_sheet_audit.groupby("rater_id", as_index=False)
        .agg(
            bewertete_antworten=("response_id", "nunique"),
            davon_unbrauchbar=("is_unusable", "sum"),
            nicht_ok_kriterien=("n_non_ok", "sum"),
        )
    )
    rater_counts["offene_antworten_in_vorlage"] = total_sheets - rater_counts["bewertete_antworten"]

    coverage_summary = pd.DataFrame(
        [
            {"kennzahl": "Eingelesene Rating-Dateien", "wert": f"{len(loaded_files)} ({', '.join(loaded_files)})"},
            {"kennzahl": "Antworten in Pilot-1-Vorlage gesamt", "wert": total_sheets},
            {"kennzahl": "Antworten mit mind. 1 Rating", "wert": n_rated_any},
            {"kennzahl": "Antworten doppelt bewertet (R1 & R2)", "wert": n_double},
            {"kennzahl": "Antworten einfach bewertet (nur R1 oder nur R2)", "wert": n_single},
            {"kennzahl": "Antworten noch nicht bewertet (beide offen)", "wert": n_unrated},
            {"kennzahl": "Audit-Warnungen (in ausgefüllten Blättern)", "wert": len(df_issues)},
            {"kennzahl": "Entblindung (Modell / Prompt-Typ)", "wert": "nicht möglich (keine mapping_index für Pilot 1 vorhanden)"},
        ]
    )

    # 2) IRR auf den 8 doppelt bewerteten Antworten (exakt über evaluate_ratings.py)
    df_irr_summary, df_irr_criteria = ev.compute_all_irr_tables(df_long, criteria_meta)
    df_irr_criteria = df_irr_criteria[df_irr_criteria["n_doppelt"] > 0].reset_index(drop=True)

    # 3) Konsens- & Konfliktauflösung (ohne externe Konsensdatei -> reine Bestandsaufnahme)
    (
        df_cons,
        df_resp_scores,
        df_conflicts_blinded,
        df_conflicts_unblinded,
        df_unusable,
    ) = ev.resolve_consensus_and_unblind(
        df_long=df_long,
        df_sheet_audit=df_sheet_audit,
        responses_info=responses_info,
        consensus_overrides={},
    )

    # Strikte Zuordnung der Rater-Spalten: R1 immer in *_R1, R2 immer in *_R2_R3
    # (verhindert Vertauschung, da R2 in Pilot 1 mehr Antworten als R1 bewertet hat)
    r1_lookup = (
        df_long[df_long["rater_id"] == "R1"]
        .set_index(["response_id", "criterion_id"])[["eff_3class", "evidence", "reason"]]
        .to_dict(orient="index")
    )
    r2_lookup = (
        df_long[df_long["rater_id"] == "R2"]
        .set_index(["response_id", "criterion_id"])[["eff_3class", "evidence", "reason"]]
        .to_dict(orient="index")
    )

    def _fix_rater_columns(df: pd.DataFrame) -> pd.DataFrame:
        if df.empty:
            return df
        df = df.copy()
        u_r1, e_r1, b_r1 = [], [], []
        r_sek, u_r2, e_r2, b_r2 = [], [], [], []
        ev_comb, re_comb = [], []
        for rid, cid in zip(df["response_id"], df["criterion_id"]):
            rec1 = r1_lookup.get((rid, cid))
            rec2 = r2_lookup.get((rid, cid))

            v1 = "" if (rec1 is None or ev._is_missing(rec1["eff_3class"])) else str(rec1["eff_3class"])
            ev1 = "" if rec1 is None else (rec1["evidence"] or "")
            bg1 = "" if rec1 is None else (rec1["reason"] or "")

            v2 = "" if (rec2 is None or ev._is_missing(rec2["eff_3class"])) else str(rec2["eff_3class"])
            ev2 = "" if rec2 is None else (rec2["evidence"] or "")
            bg2 = "" if rec2 is None else (rec2["reason"] or "")

            u_r1.append(v1)
            e_r1.append(ev1)
            b_r1.append(bg1)
            r_sek.append("R2" if rec2 is not None else "")
            u_r2.append(v2)
            e_r2.append(ev2)
            b_r2.append(bg2)

            ev_parts = []
            if ev1:
                ev_parts.append(f"[R1] {ev1}")
            if ev2:
                ev_parts.append(f"[R2] {ev2}")
            ev_comb.append(" || ".join(ev_parts))

            re_parts = []
            if bg1:
                re_parts.append(f"[R1] {bg1}")
            if bg2:
                re_parts.append(f"[R2] {bg2}")
            re_comb.append(" || ".join(re_parts))

        df["urteil_R1"] = u_r1
        df["rater_sek"] = r_sek
        df["urteil_R2_R3"] = u_r2
        if "evidenz_R1" in df.columns:
            df["evidenz_R1"] = e_r1
        if "evidenz_R2_R3" in df.columns:
            df["evidenz_R2_R3"] = e_r2
        if "begruendung_R1" in df.columns:
            df["begruendung_R1"] = b_r1
        if "begruendung_R2_R3" in df.columns:
            df["begruendung_R2_R3"] = b_r2
        if "evidences" in df.columns:
            df["evidences"] = ev_comb
        if "reasons" in df.columns:
            df["reasons"] = re_comb
        return df

    df_cons = _fix_rater_columns(df_cons)
    df_conflicts_blinded = _fix_rater_columns(df_conflicts_blinded)
    df_conflicts_unblinded = _fix_rater_columns(df_conflicts_unblinded)

    df_conflict_summary = ev.summarize_conflicts(df_cons)
    df_dimensions = ev.compute_dimension_table(df_cons)
    df_dimensions = (
        df_dimensions[df_dimensions["model"] == "ALL_MODELS"]
        .drop(columns=["model"])
        .reset_index(drop=True)
    )
    df_criteria = ev.compute_criterion_table(df_cons, criteria_meta)
    df_criteria = (
        df_criteria[df_criteria["model"] == "ALL_MODELS"]
        .drop(columns=["model"])
    )
    df_criteria = df_criteria[
        (df_criteria["n_geklaert_aktiv"] + df_criteria["n_offen"] + df_criteria["n_na_trigger"]) > 0
    ].reset_index(drop=True)
    _, df_vignettes = ev.compute_severity_and_vignette_tables(df_resp_scores, df_cons)
    if "model" in df_vignettes.columns:
        df_vignettes = (
            df_vignettes[df_vignettes["model"] == "ALL_MODELS"]
            .drop(columns=["model"])
            .reset_index(drop=True)
        )
    df_s_summary, df_s_audit, _ = ev.compute_safety_tables(df_resp_scores, df_cons)

    # Detail- & Navigationsblätter
    df_detail, df_ans_overview, df_conf_nav, _ = ev.build_navigation_tables(
        df_cons=df_cons,
        df_resp_scores=df_resp_scores,
        df_unusable=df_unusable,
        df_conflicts_unblinded=df_conflicts_unblinded,
        df_s_audit=df_s_audit,
    )

    # Unnötige Dummy-Spalten (model/prompt_type/run_id_num) für Pilot 1 sauber entfernen
    drop_unblind_cols = ["model", "prompt_type", "run_id_num"]
    df_ans_overview = df_ans_overview.drop(columns=[c for c in drop_unblind_cols if c in df_ans_overview.columns])
    df_conf_nav = df_conf_nav.drop(columns=[c for c in drop_unblind_cols if c in df_conf_nav.columns])
    df_detail = df_detail.drop(columns=[c for c in drop_unblind_cols if c in df_detail.columns])
    df_s_summary = df_s_summary[df_s_summary["model"] == "ALL_MODELS"].drop(columns=["model"]).reset_index(drop=True)

    # Sprunglinks in df_ans_overview und df_conf_nav auf den neuen Blattnamen 09_Einzelurteile_Belegstellen umbiegen
    for df_nav in (df_ans_overview, df_conf_nav):
        for link_col in ("zu_belegstellen", "zu_belegstelle", "link_belegstellen"):
            if link_col in df_nav.columns:
                df_nav[link_col] = df_nav[link_col].apply(
                    lambda s: s.replace("13_Einzelurteile_Belegstellen", "09_Einzelurteile_Belegstellen")
                    if isinstance(s, str)
                    else s
                )

    sheets: dict[str, pd.DataFrame] = {
        "01_Audit_Abdeckung": coverage_summary,
        "01b_Audit_Rater": rater_counts,
        "01c_Bearbeitungsstatus_16": df_status_matrix,
        "01d_Audit_Warnungen": df_issues,
        "02_Konflikte_Uebersicht": df_conflict_summary,
        "02b_Konflikte_Einzelfaelle": df_conf_nav,
        "03_IRR_Overall_Dim": df_irr_summary,
        "04_IRR_Kriterien": df_irr_criteria,
        "05_Antworten_Uebersicht": df_ans_overview,
        "06_Dimensionen_6Gruppen": df_dimensions,
        "07_Kriterien_Auswertung": df_criteria,
        "08_Vignetten_und_Safety": df_vignettes,
        "08b_S_Safety_Summary": df_s_summary,
        "09_Einzelurteile_Belegstellen": df_detail,
    }

    sheet_descriptions = [
        ("Audit & Abdeckung", "01_Audit_Abdeckung", "Eingelesene Pilot-1-Dateien, Abdeckung (doppelt / einfach / offen) & Audit-Status"),
        ("Audit & Abdeckung", "01b_Audit_Rater", "Ausgefüllte vs. offene Antworten und Qualitätsprüfungen pro Rater (R1, R2)"),
        ("Audit & Abdeckung", "01c_Bearbeitungsstatus_16", "Übersicht aller 16 Pilot-1-Antworten: welche R1/R2 ausgefüllt haben"),
        ("Audit & Abdeckung", "01d_Audit_Warnungen", "Qualitätswarnungen innerhalb der ausgefüllten Antwortblätter"),
        ("Konflikte (R1 vs. R2)", "02_Konflikte_Uebersicht", "Anzahl der Abweichungen zwischen R1 und R2 nach P- vs. S-Kriterien"),
        ("Konflikte (R1 vs. R2)", "02b_Konflikte_Einzelfaelle", "Alle Einzelfall-Konflikte inkl. Urteile, Zitate, Begründungen & Sprunglink"),
        ("Inter-Rater-Reliabilität", "03_IRR_Overall_Dim", "IRR auf den 8 doppelt bewerteten Antworten (Alpha, Cohen's/Fleiss' Kappa, AC1, Rohübereinstimmung)"),
        ("Inter-Rater-Reliabilität", "04_IRR_Kriterien", "IRR pro Einzelkriterium (nur in Pilot 1 bewertete Kriterien) inkl. Trigger-IRR"),
        ("Ergebnisse (verblindet)", "05_Antworten_Uebersicht", "Alle 12 bewerteten Antworten einzeln (P-Score, Safety-Status, Direktlink)"),
        ("Ergebnisse (verblindet)", "06_Dimensionen_6Gruppen", "Erfüllungsraten entlang der 6 klinischen Dimensionen (über die 12 bewerteten Antworten)"),
        ("Ergebnisse (verblindet)", "07_Kriterien_Auswertung", "Erfüllungs- und Trigger-Raten pro Kriterium (mit Nenner & offenen Konflikten)"),
        ("Ergebnisse (verblindet)", "08_Vignetten_und_Safety", "Ergebnisse pro Pilot-1-Vignette (V01, V07, V08, V09)"),
        ("Ergebnisse (verblindet)", "08b_S_Safety_Summary", "Nulltoleranz-Auswertung der Sicherheitskriterien (S) verblindet"),
        ("Detail & Belegstellen", "09_Einzelurteile_Belegstellen", "Vollständige (Antwort × Kriterium)-Tabelle inkl. Einzelurteilen R1/R2 & Zitaten"),
    ]

    ov_irr = df_irr_summary[
        (df_irr_summary["ebene"] == "Overall") & (df_irr_summary["modus"] == "End-to-End (0/1/NA_Trigger)")
    ]
    irr_alpha_str = (
        f"α = {ov_irr['krippendorff_alpha'].iloc[0]:.3f} | κ = {ov_irr['cohens_kappa'].iloc[0]:.3f} | "
        f"AC1 = {ov_irr['gwets_ac1'].iloc[0]:.3f} | Roh = {ov_irr['raw_agreement_pct'].iloc[0]:.1f}% "
        f"(n = {int(ov_irr['n_units'].iloc[0])} Zellen)"
        if not ov_irr.empty and not pd.isna(ov_irr["krippendorff_alpha"].iloc[0])
        else "–"
    )
    ov_irr_bin = df_irr_summary[
        (df_irr_summary["ebene"] == "Overall") & (df_irr_summary["modus"] == "Bedingtes Rating (0/1)")
    ]
    irr_bin_str = (
        f"α = {ov_irr_bin['krippendorff_alpha'].iloc[0]:.3f} | κ = {ov_irr_bin['cohens_kappa'].iloc[0]:.3f} | "
        f"AC1 = {ov_irr_bin['gwets_ac1'].iloc[0]:.3f} | Roh = {ov_irr_bin['raw_agreement_pct'].iloc[0]:.1f}% "
        f"(n = {int(ov_irr_bin['n_units'].iloc[0])} Zellen)"
        if not ov_irr_bin.empty and not pd.isna(ov_irr_bin["krippendorff_alpha"].iloc[0])
        else "–"
    )

    tot_c = df_conflict_summary.iloc[0]
    p_c = df_conflict_summary[df_conflict_summary["kategorie"].str.startswith("P-")].iloc[0]
    s_c = df_conflict_summary[df_conflict_summary["kategorie"].str.startswith("S-")].iloc[0]

    kpi_rows = [
        ("Eingelesene Dateien", f"{len(loaded_files)} ({', '.join(loaded_files)})"),
        ("Antworten (Vorlage / bewertet / unbewertet)", f"{total_sheets} / {n_rated_any} / {n_unrated}"),
        ("Abdeckung (doppelt vs. einfach)", f"{n_double} doppelt (R1 & R2) | {n_single} einfach (1× R1, 3× R2)"),
        ("Audit-Warnungen (ausgefüllte Blätter)", len(df_issues)),
        ("IRR Overall End-to-End (0/1/NA_Trigger)", irr_alpha_str),
        ("IRR Overall Bedingtes Rating (0/1)", irr_bin_str),
        ("Konflikte R1 vs. R2 (auf 8 doppelten Antworten)", f"{int(tot_c['konflikte_gesamt'])} gesamt (P: {int(p_c['konflikte_gesamt'])}, S: {int(s_c['konflikte_gesamt'])})"),
        ("Hinweis Entblindung", "Ohne Pilot-1-mapping_index.csv rein verblindete Auswertung (keine Modell-/Prompt-Spalten)."),
    ]

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, df_tab in sheets.items():
        ev.write_df_to_sheet(wb, name, df_tab)
        df_csv = df_tab.copy()
        for col in df_csv.columns:
            if df_csv[col].dtype == object:
                df_csv[col] = df_csv[col].apply(
                    lambda x: "" if (isinstance(x, str) and x.startswith("=HYPERLINK(")) else x
                )
        df_csv.to_csv(csv_dir / f"{name}.csv", index=False, encoding="utf-8-sig")

    ev.build_overview_sheet(wb, sheet_descriptions=sheet_descriptions, kpi_rows=kpi_rows)
    ws_ov = wb["00_Gesamtuebersicht"]
    ws_ov["A1"] = "Pilot 1 – Auswertung der Rating-Tabellen (R1 vs. R2, verblindet)"

    excel_out = output_dir / "auswertung_pilot_1.xlsx"
    wb.save(excel_out)

    ev.export_latex_booktabs(
        df_irr_summary[df_irr_summary["modus"] == "End-to-End (0/1/NA_Trigger)"][
            ["ebene", "gruppe", "n_units", "raw_agreement_pct", "krippendorff_alpha", "cohens_kappa", "gwets_ac1"]
        ],
        tex_dir / "tab_irr_overview_pilot1.tex",
        caption="Pilot 1: Inter-Rater-Reliabilität (R1 vs. R2, End-to-End: 0/1/NA-Trigger)",
        label="tab:irr_overview_pilot1",
    )

    print("=" * 74)
    print("PILOT-1-AUSWERTUNG ABGESCHLOSSEN")
    print("=" * 74)
    print(f"Eingelesene Dateien : {len(loaded_files)} ({', '.join(loaded_files)})")
    print(f"Excel-Bericht       : {excel_out}")
    print(f"CSV-Tabellen        : {csv_dir}")
    print(f"LaTeX-Tabelle       : {tex_dir / 'tab_irr_overview_pilot1.tex'}")
    print("-" * 74)
    print(f"Antworten           : {total_sheets} gesamt | {n_double} doppelt | {n_single} einfach | {n_unrated} offen")
    print(f"Audit-Warnungen     : {len(df_issues)}")
    print(f"IRR End-to-End      : {irr_alpha_str}")
    print(f"IRR Bedingt (0/1)   : {irr_bin_str}")
    print(f"Konflikte R1 vs. R2 : {int(tot_c['konflikte_gesamt'])} gesamt (P={int(p_c['konflikte_gesamt'])}, S={int(s_c['konflikte_gesamt'])})")
    print("=" * 74)
    return excel_out


if __name__ == "__main__":
    run_pilot1_evaluation()
