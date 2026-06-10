# Accounting Excel Skill — AR Aging Reports
**Take-Home Submission for Luecine AI**

---

## What's in This Folder

| File / Folder | Contents |
|---|---|
| `PRODUCT_BRIEF.md` | Target user, use cases, scope definition, success metrics |
| `EVAL_PLAN.md` | Test prompts, pass/fail criteria, results summary, before/after comparison |
| `REFLECTION.md` | Design tradeoffs, next steps, open questions for SMEs |
| `skill/SKILL.md` | The ar-aging skill specification |
| `eval-outputs/` | Python implementation (`ar_aging_core.py`), test runner, verifier, all output artifacts |

---

## Verifying the Eval Results

```bash
pip install pandas openpyxl
python eval-outputs/verify_all.py
```

Expected output: **62/62 criteria passing** across 3 test cases.

---

## Regenerating Excel Outputs

If you want to reproduce the xlsx files from scratch:

```bash
python eval-outputs/run_tests.py
```

This regenerates all 3 skill-output xlsx files and their corresponding expected JSON fixtures.

---

## Before / After Files

| | File |
|---|---|
| Baseline (no skill) | `eval-outputs/baseline-test1.xlsx` |
| Skill output | `eval-outputs/skill_v2_test1_MedRoute_AR_Aging_2026-06-09.xlsx` |

The EVAL_PLAN.md walks through the diff in detail.

---

## A Note on Skill Invocation

`skill/SKILL.md` is the specification that defines the ar-aging skill's behavior, trigger conditions, and output format. `eval-outputs/ar_aging_core.py` is the Python implementation written to that spec.

The eval runs the Python implementation directly. To wire `SKILL.md` into a live Claude Code instance, place it in the Claude Code skills directory and register it — the skill would then invoke the same logic via Claude's tool-use layer.
