"""Freeze the domain expert's final instrument registry (roadmap items A2 + A3).

Inputs
  - The expert's final list: 151 suicide screening/assessment instruments
    (Additional_file_3_LOINC_151_Suicide_Tools.xlsx, received 2026-11-27).
  - The expert's earlier v1 classification of all 194 pipeline tools; this
    supplies the removal category and reason for the non-instruments.
  - The pipeline's unfiltered join (194 canonical tools; scope and frequency per tool).

Outputs (data/registry/)
  - instrument_registry_v1.csv: the frozen registry and single source of truth
    for which tools are in scope. Nobody edits it by hand.
  - registry_changes_v1.csv: one row per pipeline tool (194). It records the
    outcome (retained, renamed, merged or removed) and the reason.
  - instrument_registry_v1.meta.json: version, date, source checksum, counts.

The script asserts that the registry reproduces from the pipeline data: every
retained name maps to pipeline tools, and the frequencies match after merges.
"""
import hashlib
import json
import re
from pathlib import Path

import openpyxl
import pandas as pd

VERSION = "v1"
REGISTRY_DATE = "2026-11-27"
REV = Path("docs/BMC_Submission/Revision 1")
FINAL_XLSX = REV / "Expert_Inputs/Additional_file_3_LOINC_151_Suicide_Tools.xlsx"
V1_XLSX = REV / "Expert_Inputs/Additional_file_1_Tool_List_4_with_classification_Claud_v1.xlsx"
# The unfiltered join (all pipeline tools); tool_list_consolidated.csv is registry-filtered.
PIPELINE_JOIN_ALL = REV / "Supporting_Material/tool_kpi_joined_all_tools.csv"
OUT_DIR = Path("data/registry")
# The domain expert's signed-off review of this build (A4); its decisions are applied below.
SIGNOFF_XLSX = REV / "Registry_SignOff_v1.xlsx"
SIGNOFF_DATE = "2026-11-27"
# Category wording for the four removals where the expert gave a different reason than proposed
# (their own explanation is kept verbatim in reference_or_note).
EXPERT_CATEGORY = {
    "MHSAFE probes": "Framework/Program/Protocol/Toolkit",
    "Assessment of the Frequency and Extent of the Desire to Die (AFEDD)":
        "Desire-to-die measure in serious illness, not a suicide-risk measure",
    "Desire for Death Rating Scale (DDRS)":
        "Desire-to-die measure in serious illness, not a suicide-risk measure",
    "Measurement of Suicidal Protection": "Protective-factor questionnaire, not a suicide-risk measure",
}

# Pipeline name -> final registry name, where plain normalisation can't match them.
# Plain normalisation strips non-ASCII characters, so names that differ only in
# apostrophes or dashes still match. One rename and one merge need an explicit entry.
EXPLICIT_MAP = {
    "plutchikssuicideriskscale": "Plutchika Suicide Risk Scale",
    "scid": "Structured Clinical Interview for DSM-IV (SCID)",
    "pattersonsuicideriskassessmenttool": "SAD PERSONS Scale (SPS)",
}
MERGES = {"pattersonsuicideriskassessmenttool"}

# Removed by the expert's final review but classed as instruments in v1, so v1
# gives no removal reason. These categories are PROPOSALS for the expert to
# confirm at sign-off (A4).
PROPOSED_REMOVAL = {
    "Alexian Brothers Urge to Self-Injure Scale (ABUSI)": "Non-suicidal self-injury measure",
    "Deliberate Self-Harm Inventory (DSHI)": "Non-suicidal self-injury measure",
    "Self-Injurious Thoughts and Behaviors Questionnaire-Nonsuicidal (SITBQ-NS)": "Non-suicidal self-injury measure",
    "The Non-Suicidal Self-Injury Assessment Tool (NSSI-AT)": "Non-suicidal self-injury measure",
    "Depression, Anxiety and Stress Scale (DASS-21)": "General mental-health measure without a suicide item/subscale",
    "Child Behavior Checklist (CBCL)": "General mental-health measure without a suicide item/subscale",
    "Male Depression Risk Scale (MDRS-22)": "General mental-health measure without a suicide item/subscale",
    "WHO Composite International Diagnostic Interview (CIDI)": "General diagnostic interview / survey instrument",
    "MyHEARTSMAP": "Broad psychosocial screen; suicide risk not a defined item/subscale",
    "Proxy Mental Wellness Tool-3 (mwTool-3-proxy)": "Broad psychosocial screen; suicide risk not a defined item/subscale",
    "Screening Wizard": "Broad psychosocial screen; suicide risk not a defined item/subscale",
    "MHSAFE probes": "Interview probes, not a named validated instrument",
    "Assessment of the Frequency and Extent of the Desire to Die (AFEDD)": "Primary source not verifiable",
    "Desire for Death Rating Scale (DDRS)": "Primary source not verifiable",
    "Measurement of Suicidal Protection": "Primary source not verifiable",
}


def key(name: str) -> str:
    """Normalise a tool name for matching: ASCII only, lower case, alphanumerics only."""
    return re.sub(r"[^a-z0-9]", "", str(name).lower().encode("ascii", "ignore").decode())


def read_sheet(path: Path, sheet=None) -> pd.DataFrame:
    wb = openpyxl.load_workbook(path, read_only=True)
    ws = wb[sheet] if sheet else wb.worksheets[0]
    rows = [r for r in ws.iter_rows(values_only=True) if any(c not in (None, "") for c in r)]
    return pd.DataFrame(rows[1:], columns=[str(c).strip() for c in rows[0]])


def proposed_reason(name: str):
    for prefix, reason in PROPOSED_REMOVAL.items():
        if name.startswith(prefix):
            return reason
    return None


def load_signoff():
    """(name_fixes, removal_decisions) from the expert's signed-off workbook, or empty if absent."""
    if not SIGNOFF_XLSX.exists():
        return {}, {}
    q = pd.read_excel(SIGNOFF_XLSX, sheet_name="Questions", keep_default_na=False, dtype=str)
    names, removals = {}, {}
    for _, r in q.iterrows():
        tool, prop = r["Tool (as extracted)"].strip(), r["Proposed"].strip()
        dec, note = r["Your decision"].strip(), r["Your comment / corrected reason"].strip()
        assert dec, f"sign-off item without a decision: {tool}"
        if r["Item type"] == "Tool name":
            if dec == "Use proposed name":
                names[tool] = prop
            elif dec != "Keep current name":
                raise ValueError(f"unhandled name decision for {tool}: {dec} / {note}")
        else:
            assert dec != "Keep in registry", f"expert kept {tool}; update the registry file first"
            removals[tool] = (dec, prop, note)
    return names, removals


def expert_category(tool):
    for prefix, cat in EXPERT_CATEGORY.items():
        if tool.startswith(prefix):
            return cat
    return None


def main():
    name_fixes, signoff = load_signoff()
    final = read_sheet(FINAL_XLSX)
    final = final.rename(columns={
        "Rank (by Frequency)": "rank", "Canonical Tool Name": "canonical_tool_name",
        "Scope": "scope", "Frequency": "frequency",
        "Justification / Reference": "justification_reference"})
    for c in ["canonical_tool_name", "scope", "justification_reference"]:
        final[c] = final[c].astype(str).str.strip()
    final["canonical_tool_name"] = final["canonical_tool_name"].map(lambda n: name_fixes.get(n, n))
    final["rank"] = final["rank"].astype(int)
    final["frequency"] = final["frequency"].astype(int)

    v1 = read_sheet(V1_XLSX, "Tool List")
    v1_by_key = {key(n): r for n, r in zip(v1["Canonical Tool Name"], v1.to_dict("records"))}

    pipe = (pd.read_csv(PIPELINE_JOIN_ALL)
            .groupby(["canonical_tool_name", "scope"]).size().reset_index(name="frequency")
            .sort_values(["frequency", "canonical_tool_name"], ascending=[False, True]))
    final_by_key = {key(n): n for n in final["canonical_tool_name"]}
    final_scope = dict(zip(final["canonical_tool_name"], final["scope"]))

    rows = []
    for _, p in pipe.iterrows():
        k = key(p["canonical_tool_name"])
        target = EXPLICIT_MAP.get(k) or final_by_key.get(k)
        target = name_fixes.get(target, target)
        v1row = v1_by_key.get(k, {})
        v1_class = str(v1row.get("Classification Decision", "")).strip()
        if target:
            if k in MERGES:
                outcome = "merged"
            elif target != p["canonical_tool_name"]:
                outcome = "renamed"
            else:
                outcome = "retained"
            category, reason, basis = "", "", ""
        else:
            outcome = "removed"
            if v1_class.startswith(("NOT a", "Ambiguous")):
                if v1_class.startswith("Ambiguous"):
                    category = "Ambiguous generic label, not a specific named instrument"
                else:
                    category = v1_class.split("—", 1)[-1].strip()
                reason = str(v1row.get("Justification / Reference", "")).strip()
                basis = "expert v1 classification"
            else:
                category = proposed_reason(p["canonical_tool_name"]) or "UNSPECIFIED"
                reason = str(v1row.get("Justification / Reference", "")).strip()
                basis = "expert final review; category PROPOSED, confirm at sign-off (A4)"
                decision = signoff.get(p["canonical_tool_name"])
                if decision:
                    dec, _, note = decision
                    if dec == "Agree":
                        basis = f"expert sign-off {SIGNOFF_DATE}: proposed reason agreed"
                    else:
                        category = expert_category(p["canonical_tool_name"]) or "UNSPECIFIED"
                        basis = f"expert sign-off {SIGNOFF_DATE}: expert's own reason"
                        reason = f"Expert: {note}" + (f" | Earlier note: {reason}" if reason else "")
        rows.append({
            "pipeline_tool_name": p["canonical_tool_name"],
            "pipeline_scope": p["scope"],
            "pipeline_frequency": int(p["frequency"]),
            "outcome": outcome,
            "registry_tool_name": target or "",
            "registry_scope": final_scope.get(target, "") if target else "",
            "scope_changed": bool(target) and final_scope.get(target) != p["scope"],
            "removal_category": category,
            "removal_basis": basis,
            "reference_or_note": reason,
        })
    changes = pd.DataFrame(rows)

    # Checks: the registry reproduces from the pipeline data.
    kept = changes[changes.outcome != "removed"]
    assert set(kept.registry_tool_name) == set(final.canonical_tool_name), \
        set(final.canonical_tool_name) ^ set(kept.registry_tool_name)
    rebuilt = kept.groupby("registry_tool_name").pipeline_frequency.sum()
    expected = final.set_index("canonical_tool_name").frequency
    bad = rebuilt[rebuilt != expected.reindex(rebuilt.index)]
    assert bad.empty, bad
    assert len(final) == 151 and final.frequency.sum() == 558
    assert sorted(final["rank"]) == list(range(1, len(final) + 1))
    assert (changes.removal_category == "UNSPECIFIED").sum() == 0, \
        changes[changes.removal_category == "UNSPECIFIED"].pipeline_tool_name.tolist()

    if signoff:
        leftover = changes[changes.removal_basis.str.contains("PROPOSED")]
        assert leftover.empty, leftover.pipeline_tool_name.tolist()
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    reg = final[["rank", "canonical_tool_name", "scope", "frequency", "justification_reference"]]
    reg = reg.sort_values("rank")
    reg.to_csv(OUT_DIR / f"instrument_registry_{VERSION}.csv", index=False, encoding="utf-8")
    changes.to_csv(OUT_DIR / f"registry_changes_{VERSION}.csv", index=False, encoding="utf-8")

    meta = {
        "version": VERSION,
        "date": REGISTRY_DATE,
        "source_file": FINAL_XLSX.name,
        "source_sha256": hashlib.sha256(FINAL_XLSX.read_bytes()).hexdigest(),
        "definition": "Suicide screening and/or assessment instruments (domain expert's final verdict)",
        "instruments": int(len(reg)),
        "records": int(reg.frequency.sum()),
        "scope_counts": reg.scope.value_counts().to_dict(),
        "pipeline_tools": int(len(changes)),
        "outcomes": changes.outcome.value_counts().to_dict(),
        "removed_records": int(changes[changes.outcome == "removed"].pipeline_frequency.sum()),
        "expert_signoff": None if not signoff else {
            "date": SIGNOFF_DATE,
            "by": "domain expert (co-author)",
            "workbook": SIGNOFF_XLSX.name,
            "removal_reasons_agreed": sum(d[0] == "Agree" for d in signoff.values()),
            "removal_reasons_changed": sum(d[0] != "Agree" for d in signoff.values()),
            "names_corrected": len(name_fixes),
        },
    }
    (OUT_DIR / f"instrument_registry_{VERSION}.meta.json").write_text(
        json.dumps(meta, indent=2, ensure_ascii=False), encoding="utf-8")
    print(json.dumps(meta, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()
