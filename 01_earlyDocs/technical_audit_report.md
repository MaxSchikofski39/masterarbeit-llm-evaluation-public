# Prüfbericht ruleCatalogue_v4.json

| Prüfung | Ergebnis | Detail |
|---|---|---|
| Schema-Validität (Regeln gültig) | BESTANDEN | 77 von 77 Regeln gültig (100 %) |
| Eindeutige Regel-IDs | BESTANDEN | 77 von 77 eindeutig |
| Eindeutige Ausnahme-IDs | BESTANDEN | 11 von 11 eindeutig |
| Eindeutige legacy_id | BESTANDEN | 77 von 77 eindeutig |
| Kriterien-/Ausnahme-IDs gehören zur eigenen Regel | BESTANDEN |  |
| Keine verwaisten Quellen-/Regelverweise | BESTANDEN | 59 von 59 Verweisen lösen auf |
| Keine exakten Dubletten (Quelle+Aktion+Kriterien+Exzerpt, Aktion+Beschreibung) | BESTANDEN | 0 gefunden |
| Keine Beinahe-Dubletten (gleiche Aktion + gleiche Kriterien + Beschreibungsähnlichkeit ≥ 0,85) | BESTANDEN | 0 Paare |
| recommendation_number passt zur source_unit_id | BESTANDEN |  |
| Alle Regeln validation_status = verified_against_source | BESTANDEN |  |
| IDs lückenlos fortlaufend R-0001… | BESTANDEN |  |
| Decision Log: jede Entfernung begründet | BESTANDEN | 10 Entfernungen, alle mit Begründung |
| Decision Log: Bilanz stimmt | BESTANDEN | 87 − 10 = 77 |
| Decision Log: überlebende Regeln existieren | BESTANDEN | 9 Verweise geprüft |

## Hinweise (keine Fehler)
- Regeln aus nummerierten Empfehlungen ohne Empfehlungsgrad (grade = null): 39 von 64
- external_references (bewusst nicht aufgelöst): 25 in 16 Regeln
- action_codes mit mehreren Regeln (verschiedene Quelle oder Kriterien, vom Reviewer als eigenständig beibehalten): 5
  - OFFER_ST_JOHNS_WORT_TRIAL: R-0030, R-0034
  - AVOID_BENZODIAZEPINES_Z_DRUGS: R-0031, R-0035
  - MUST_INCLUDE_PSYCHOEDUCATION: R-0032, R-0038
  - OFFER_IMI_ADDON: R-0036, R-0044
  - OFFER_INPATIENT_ADMISSION: R-0053, R-0054, R-0055, R-0056, R-0057
- Gleiche Quelle, gleiche Aktion und gleiche maschinenlesbare Kriterien, aber unterschiedliches Exzerpt (keine Dublette, aber gleicher Trigger): R-0053/R-0057
- Sehr ähnliche Beschreibung, aber unterschiedliche Kriterien (eigenständige Regeln): R-0036/R-0044 (0.95)
