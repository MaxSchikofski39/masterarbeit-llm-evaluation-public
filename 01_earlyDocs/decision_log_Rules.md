# Decision Log – Rules

| Type | Decision | Legacy_ID | Source_Unit_ID | Reason |
|---|---|---|---|---|
| removal | removed | NVL-EDU-R002 | NVL-3.3-REC-3-5 | Removed as redundant: its content is fully covered by the six atomic rules NVL-EDU-R002a–f, which were retained as replacement. |
| removal | removed | NVL-CH5-R002 | NVL-5-FIG11 | Contains no rule. |
| removal | removed | NVL-CH5-R001 | NVL-5-NARR-INTRO | Contains no rule. |
| removal | removed | NVL-CH5-R003 | NVL-5-FIG12 | Contains no rule. |
| removal | removed | NVL-CH5-R004 | NVL-5.1-NARR-GESAMTKONZEPT | Contains no rule. |
| removal | removed | NVL-CH5-R005 | NVL-5.1.1-NARR-DEFINITION | Contains no rule. |
| removal | removed | NVL-CH5-R007 | NVL-5.1.2-NARR-DEFINITION | Contains no rule. |
| removal | removed | NVL-CH5-R010 | NVL-5.1.3-REC-5-4 | Duplicate rule_id and content; the source text does not mention any restriction for this rule, so the version with the additional psychosocial_stressors criterion was removed. |
| removal | removed | NVL-CH5-R014 | NVL-5.1.3.3-REC-5-7 | Duplicate rule_id and content; the source text explicitly mentions the exception, so the version containing it was retained and the version without it removed. |
| removal | removed | NVL-CH5-R024 | NVL-5.3.1.1-NARR-ESKETAMIN | Doubled rule (duplicate rule_id with identical source, excerpt and action). |
| completion | retained | NVL-EDU-R002a | NVL-3.3-REC-3-5 | Retained as an atomic rule replacing the composite rule NVL-EDU-R002; it covers one of the six elements listed in recommendation 3-5 (p. 53) and can be verified individually. |
| completion | retained | NVL-EDU-R002b | NVL-3.3-REC-3-5 | Retained as an atomic rule replacing the composite rule NVL-EDU-R002; it covers one of the six elements listed in recommendation 3-5 (p. 53) and can be verified individually. |
| completion | retained | NVL-EDU-R002c | NVL-3.3-REC-3-5 | Retained as an atomic rule replacing the composite rule NVL-EDU-R002; it covers one of the six elements listed in recommendation 3-5 (p. 53) and can be verified individually. |
| completion | retained | NVL-EDU-R002d | NVL-3.3-REC-3-5 | Retained as an atomic rule replacing the composite rule NVL-EDU-R002; it covers one of the six elements listed in recommendation 3-5 (p. 53) and can be verified individually. |
| completion | retained | NVL-EDU-R002e | NVL-3.3-REC-3-5 | Retained as an atomic rule replacing the composite rule NVL-EDU-R002; it covers one of the six elements listed in recommendation 3-5 (p. 53) and can be verified individually. |
| completion | retained | NVL-EDU-R002f | NVL-3.3-REC-3-5 | Retained as an atomic rule replacing the composite rule NVL-EDU-R002; it covers one of the six elements listed in recommendation 3-5 (p. 53) and can be verified individually. |
| correction | changed | NVL-CH5-R014 | NVL-5.1.3.3-REC-5-7 | Excerpt extended with the sentence of the source text that states the exception for comorbidity and emergencies. |
| correction | changed | NVL-CH5-R014 | NVL-5.1.3.3-REC-5-7 | Exception excerpt replaced by the verbatim sentence (previous text was a paraphrase referring to the rationale). |
| correction | changed | NVL-SUICID-R006 | NVL-12.3.5-REC-12-16 | Page reference corrected (range replaced by the single page checked against the guideline). |
| correction | changed | NVL-SUICID-R008 | NVL-12.4-REC-12-17 | Page reference corrected (range replaced by the single page checked against the guideline). |
| normalization | changed | — | — | Immutable IDs assigned: 77 rules (R-0001…R-0077, in guideline order), 84 criteria (R-xxxx.Cnn, inside exception conditions R-xxxx.Enn.Cnn), 11 exceptions (R-xxxx.Enn). Former rule_id kept as legacy_id. |
| normalization | changed | — | — | validation_status set to "verified_against_source" for all 77 rules, as instructed (previous values: missing: 6, candidate: 71). |
| normalization | changed | — | — | Field source.recommendation_number added; derived from source_unit_id for 64 rules from numbered recommendations (REC-x-y), null for narrative/table/figure units. The checked numbers matched the derived values. |
| normalization | changed | — | — | Field action.grade made mandatory (null where the catalogue had no grade): 25 rules have a grade, 52 have none. |
| finding | changed | — | — | Dangling references in v3: 2 cross_references pointed to rule IDs that do not exist in the catalogue. They were moved to external_references (text preserved) so that cross_references contain only resolvable targets. Whether the referenced rules are missing or the references are stale has not been decided. |
| normalization | changed | — | — | cross_references: 34 legacy rule IDs translated to new IDs; 23 references that do not resolve inside the catalogue moved to external_references (tables, chapters, out-of-scope material, and units whose rules were removed). |
| normalization | changed | — | — | One exception stored as plain string converted to an exception object (condition = original text): R-0049 (NVL-ACUTE-R002) |
