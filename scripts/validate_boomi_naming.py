#!/usr/bin/env python3
"""Validate changed Boomi component XML files against boomi-naming-conventions.yml.

Outputs (in --out-dir):
  naming-report.xlsx   Excel report (Summary + Findings sheets)
  results.json         machine-readable results
  summary.md           short Markdown summary (PR comment / job summary)

Exit code is 0 unless the script itself crashes. The workflow decides whether to
block the merge from the error count, so the report can be emailed first.
"""
import argparse
import fnmatch
import json
import os
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
from datetime import date, datetime, timezone

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

SEVERITY_ORDER = {"error": 0, "warning": 1, "info": 2}


# ----------------------------------------------------------------------------
# Helpers
# ----------------------------------------------------------------------------
def glob_to_regex(glob: str) -> re.Pattern:
    """Translate a glob with ** support into a regex."""
    out, i = "", 0
    while i < len(glob):
        c = glob[i]
        if c == "*":
            if glob[i : i + 3] == "**/":
                out += "(?:.*/)?"
                i += 3
                continue
            if glob[i : i + 2] == "**":
                out += ".*"
                i += 2
                continue
            out += "[^/]*"
        elif c == "?":
            out += "[^/]"
        else:
            out += re.escape(c)
        i += 1
    return re.compile("^" + out + "$")


def matches_any(path: str, globs) -> bool:
    return any(glob_to_regex(g).match(path) for g in globs or [])


def local_name(tag: str) -> str:
    """'{ns}Component' or 'bns:Component' -> 'Component'."""
    return tag.rsplit("}", 1)[-1].split(":")[-1]


def pattern_to_regex(pattern: str, tokens: dict) -> re.Pattern:
    """Build a full-match regex from a template such as '{system_type}-{entity}-MAP'."""
    out = ""
    for part in re.split(r"(\{\w+\})", pattern):
        m = re.fullmatch(r"\{(\w+)\}", part)
        if m:
            tok = tokens[m.group(1)]
            if "allowed_values" in tok:
                out += "(?:" + "|".join(re.escape(v) for v in tok["allowed_values"]) + ")"
            else:
                out += "(?:" + tok["regex"] + ")"
        else:
            out += re.escape(part)
    return re.compile("^" + out + "$")


def normalize_name(name: str) -> str:
    """Best-effort suggestion: uppercase, hyphen separators only."""
    s = re.sub(r"[^A-Za-z0-9]+", "-", name).strip("-")
    return s.upper()


def git_changed_files(base: str, head: str, change_types):
    """Return [(path, change)] for files changed between base and head."""
    out = subprocess.run(
        ["git", "diff", "--name-status", "-M", f"{base}...{head}"],
        check=True, capture_output=True, text=True,
    ).stdout
    status_map = {"A": "added", "M": "modified", "R": "renamed", "D": "deleted"}
    files = []
    for line in out.splitlines():
        parts = line.split("\t")
        change = status_map.get(parts[0][0], "other")
        if change in change_types:
            files.append((parts[-1], change))
    return files


# ----------------------------------------------------------------------------
# Validation
# ----------------------------------------------------------------------------
class Validator:
    def __init__(self, cfg: dict):
        self.cfg = cfg
        self.tokens = cfg.get("tokens", {})
        self.default_sev = cfg.get("agent", {}).get("default_severity", "error")
        self.ident = cfg["agent"]["identify_component"]
        self.findings = []
        self.skipped = []          # (file, reason)
        self.checked = []          # component names checked
        self.not_evaluated = set() # rule ids that need the semantic review

    # -- exceptions ----------------------------------------------------------
    def exempt(self, path: str, name: str, rule_id: str) -> bool:
        today = date.today()
        for ex in self.cfg.get("exceptions", []) or []:
            exp = ex.get("expires")
            if exp:
                exp_date = exp if isinstance(exp, date) else datetime.strptime(str(exp), "%Y-%m-%d").date()
                if today > exp_date:
                    continue  # exception expired
            if ex.get("path_glob") and matches_any(path, [ex["path_glob"]]):
                if ex.get("skip_all") or rule_id in ex.get("skip_rules", []):
                    return True
            if ex.get("component_name") == name:
                if ex.get("skip_all") or rule_id in ex.get("skip_rules", []):
                    return True
        return False

    def add(self, comp, rule, detail, expected=None, example=None):
        rid = rule["id"]
        if self.exempt(comp["file"], comp["name"], rid):
            return
        self.findings.append({
            "file": comp["file"],
            "change": comp["change"],
            "component_name": comp["name"],
            "component_type": comp["type"],
            "folder": comp["folder"],
            "rule_id": rid,
            "severity": rule.get("severity", self.default_sev),
            "rule_description": rule.get("description", ""),
            "detail": detail,
            "expected_pattern": expected or "",
            "example": example or "",
            "suggested_name": normalize_name(comp["name"]) if normalize_name(comp["name"]) != comp["name"] else "",
        })

    # -- parsing -------------------------------------------------------------
    def read_component(self, path: str, change: str):
        try:
            root = ET.parse(path).getroot()
        except (ET.ParseError, OSError) as e:
            comp = {"file": path, "change": change, "name": os.path.basename(path), "type": "", "folder": ""}
            self.add(comp, {"id": "X000", "severity": "error", "description": "File must be valid XML"},
                     f"Could not parse file: {e}")
            return None
        if local_name(root.tag) != local_name(self.ident["root_element"]):
            self.skipped.append((path, f"Root element '{local_name(root.tag)}' is not a Boomi component"))
            return None
        name = root.get(self.ident["name_attribute"])
        if not name:
            comp = {"file": path, "change": change, "name": os.path.basename(path), "type": "", "folder": ""}
            self.add(comp, {"id": "X001A", "severity": "error", "description": "Component must have a name"},
                     f"Attribute '{self.ident['name_attribute']}' is missing")
            return None
        return {
            "file": path,
            "change": change,
            "name": name,
            "type": root.get(self.ident["type_attribute"]) or "",
            "folder": root.get(self.ident["folder_attribute"]) or "",
        }

    # -- rules ---------------------------------------------------------------
    def check_global(self, comp):
        name = comp["name"]
        for rule in self.cfg.get("global_rules", []):
            if "regex" in rule and not re.search(rule["regex"], name):
                self.add(comp, rule, f"Name '{name}' does not match {rule['regex']}")
            if "max_length" in rule and len(name) > rule["max_length"]:
                self.add(comp, rule, f"Name is {len(name)} characters; maximum is {rule['max_length']}")
            if "disallowed_words" in rule:
                cs = rule.get("case_sensitive", True)
                banned = rule["disallowed_words"] if cs else [w.casefold() for w in rule["disallowed_words"]]
                for word in re.split(r"[^A-Za-z0-9]+", name):
                    w = word if cs else word.casefold()
                    if w and w in banned:
                        self.add(comp, rule, f"Name contains disallowed word '{word}'")
            for pat in rule.get("disallowed_patterns", []):
                if re.search(pat, name):
                    self.add(comp, rule, f"Name matches disallowed pattern {pat}")

    def check_component_rules(self, comp):
        for spec in self.cfg.get("components", {}).values():
            if not fnmatch.fnmatchcase(comp["type"], spec["match"]["type"]):
                continue
            for rule in spec.get("rules", []):
                cond = rule.get("applies_when", {})
                if "name_starts_with" in cond and not comp["name"].startswith(cond["name_starts_with"]):
                    continue
                if "pattern" in rule:
                    rx = pattern_to_regex(rule["pattern"], self.tokens)
                    if not rx.match(comp["name"]):
                        self.add(comp, rule, f"Name '{comp['name']}' does not match the required pattern",
                                 expected=rule["pattern"], example=rule.get("example"))
                elif "regex" in rule:
                    if not re.search(rule["regex"], comp["name"]):
                        self.add(comp, rule, f"Name '{comp['name']}' does not match {rule['regex']}",
                                 example=rule.get("example"))
                elif "check" in rule:
                    self.not_evaluated.add(rule["id"])

    def check_folder(self, comp):
        for rule in self.cfg.get("folder_rules", []):
            mapping = rule.get("category_to_type", {})
            expected = [cat for cat, types in mapping.items()
                        if any(fnmatch.fnmatchcase(comp["type"], t) for t in types)]
            if not expected:
                continue
            category = comp["folder"].rstrip("/").split("/")[-1] if comp["folder"] else ""
            if category not in expected:
                self.add(comp, rule,
                         f"Component of type '{comp['type']}' is in folder '{category or '(none)'}'; "
                         f"expected: {', '.join(expected)}")

    def run(self, files):
        scope = self.cfg["agent"].get("scope", {})
        for path, change in files:
            if not path.lower().endswith(".xml"):
                continue
            if scope.get("include_paths") and not matches_any(path, scope["include_paths"]):
                continue
            if matches_any(path, scope.get("exclude_paths")):
                continue
            comp = self.read_component(path, change)
            if not comp:
                continue
            self.checked.append(comp["name"])
            self.check_global(comp)
            self.check_component_rules(comp)
            self.check_folder(comp)
        self.findings.sort(key=lambda f: (SEVERITY_ORDER.get(f["severity"], 9), f["file"], f["rule_id"]))


# ----------------------------------------------------------------------------
# Reports
# ----------------------------------------------------------------------------
def write_excel(path, meta, v: Validator):
    wb = Workbook()
    head_fill = PatternFill("solid", fgColor="1F3864")
    head_font = Font(bold=True, color="FFFFFF")
    sev_fill = {"error": PatternFill("solid", fgColor="F8CBAD"),
                "warning": PatternFill("solid", fgColor="FFE699")}

    # Summary
    ws = wb.active
    ws.title = "Summary"
    rows = [
        ("Result", meta["result"]),
        ("Repository", meta["repo"]),
        ("Pull request", meta["pr"]),
        ("Commit", meta["sha"]),
        ("Run", meta["run_url"]),
        ("Generated (UTC)", meta["generated"]),
        ("Components checked", len(v.checked)),
        ("Errors", meta["errors"]),
        ("Warnings", meta["warnings"]),
        ("Components with findings", len({(f["file"]) for f in v.findings})),
        ("Rules needing semantic/manual review (not evaluated)", ", ".join(sorted(v.not_evaluated)) or "None"),
        ("Files skipped (not Boomi components)", len(v.skipped)),
    ]
    for r in rows:
        ws.append(r)
    for row in ws.iter_rows(min_row=1, max_row=len(rows)):
        row[0].font = Font(bold=True)
        row[1].alignment = Alignment(wrap_text=True, vertical="top")
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 70

    # Findings
    wf = wb.create_sheet("Findings")
    cols = [("Severity", "severity", 11), ("Rule ID", "rule_id", 10), ("Component name", "component_name", 42),
            ("Component type", "component_type", 20), ("File", "file", 55), ("Change", "change", 10),
            ("Folder", "folder", 30), ("Problem", "detail", 60), ("Rule description", "rule_description", 50),
            ("Expected pattern", "expected_pattern", 40), ("Example", "example", 38),
            ("Suggested name", "suggested_name", 38)]
    wf.append([c[0] for c in cols])
    for i, c in enumerate(cols, 1):
        cell = wf.cell(row=1, column=i)
        cell.fill, cell.font = head_fill, head_font
        wf.column_dimensions[get_column_letter(i)].width = c[2]
    for f in v.findings:
        wf.append([f[c[1]] for c in cols])
        sev = f["severity"]
        if sev in sev_fill:
            wf.cell(row=wf.max_row, column=1).fill = sev_fill[sev]
    for row in wf.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    wf.freeze_panes = "A2"
    wf.auto_filter.ref = wf.dimensions
    wb.save(path)


def write_summary_md(path, meta, v: Validator, limit=25):
    lines = [f"### Boomi naming standards: {meta['result']}",
             f"Errors: **{meta['errors']}**, warnings: **{meta['warnings']}**, components checked: {len(v.checked)}", ""]
    if v.findings:
        lines += ["| Severity | Rule | Component | Problem |", "|---|---|---|---|"]
        for f in v.findings[:limit]:
            detail = f["detail"].replace("|", "\\|")
            lines.append(f"| {f['severity']} | {f['rule_id']} | `{f['component_name']}` | {detail} |")
        if len(v.findings) > limit:
            lines.append(f"\n...and {len(v.findings) - limit} more. See the attached Excel report.")
        if meta["errors"]:
            lines.append("\n**Merge is blocked until all error-severity findings are fixed.**")
        else:
            lines.append("\nNo errors: merge is allowed. Please fix the warnings in a later release.")
    with open(path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")


# ----------------------------------------------------------------------------
# Main
# ----------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rules", default="boomi-naming-conventions.yml")
    ap.add_argument("--base", help="base commit SHA of the PR")
    ap.add_argument("--head", help="head commit SHA of the PR")
    ap.add_argument("--files", nargs="*", help="explicit files to check (skips git diff)")
    ap.add_argument("--out-dir", default="naming-report")
    ap.add_argument("--repo", default=os.getenv("GITHUB_REPOSITORY", ""))
    ap.add_argument("--pr", default="")
    ap.add_argument("--run-url", default="")
    args = ap.parse_args()

    with open(args.rules, encoding="utf-8") as fh:
        cfg = yaml.safe_load(fh)

    change_types = cfg["agent"].get("scope", {}).get("change_types", ["added", "modified", "renamed"])
    if args.files:
        files = [(f, "modified") for f in args.files]
    elif args.base and args.head:
        files = git_changed_files(args.base, args.head, change_types)
    else:
        ap.error("provide --base and --head, or --files")

    v = Validator(cfg)
    v.run(files)

    errors = sum(1 for f in v.findings if f["severity"] == "error")
    warnings = sum(1 for f in v.findings if f["severity"] == "warning")
    result = "FAILED (errors found)" if errors else ("PASSED WITH WARNINGS" if warnings else "PASSED")
    meta = {"result": result, "repo": args.repo, "pr": args.pr, "sha": args.head or "",
            "run_url": args.run_url, "errors": errors, "warnings": warnings,
            "generated": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")}

    os.makedirs(args.out_dir, exist_ok=True)
    xlsx = os.path.join(args.out_dir, "naming-report.xlsx")
    write_excel(xlsx, meta, v)
    write_summary_md(os.path.join(args.out_dir, "summary.md"), meta, v)
    with open(os.path.join(args.out_dir, "results.json"), "w", encoding="utf-8") as fh:
        json.dump({"meta": meta, "findings": v.findings, "skipped": v.skipped}, fh, indent=2, default=str)

    print(f"{result}: {errors} error(s), {warnings} warning(s), {len(v.checked)} component(s) checked")
    for f in v.findings:
        print(f"  [{f['severity'].upper()}] {f['rule_id']} {f['component_name']}: {f['detail']}")

    out = os.getenv("GITHUB_OUTPUT")
    if out:
        with open(out, "a", encoding="utf-8") as fh:
            fh.write(f"errors={errors}\nwarnings={warnings}\ntotal={errors + warnings}\n"
                     f"result={result}\nreport={xlsx}\n")
    step_summary = os.getenv("GITHUB_STEP_SUMMARY")
    if step_summary:
        with open(step_summary, "a", encoding="utf-8") as fh:
            fh.write(open(os.path.join(args.out_dir, "summary.md"), encoding="utf-8").read())
    return 0


if __name__ == "__main__":
    sys.exit(main())
