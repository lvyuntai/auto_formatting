---
name: paper-format-reviser
description: Analyze and revise thesis DOCX files against built-in paper format profiles. Use when Codex needs to inspect, validate, normalize, or repair academic paper formatting, especially Chinese undergraduate thesis documents using the NUIST default profile, GB/T 7714-2015 references, DOCX templates, or user-confirmed format fixes.
---

# Paper Format Reviser

## Workflow

1. Identify the target profile. Use `niu-undergrad-thesis` unless the user provides a more specific profile or template.
2. Analyze the DOCX before editing. Run `scripts/validate_thesis_format.py <docx>` to produce a JSON issue report.
3. Explain issues by category: page setup, structure, typography, abstract, keywords, references, captions, tables, and formulas.
4. Apply only user-approved fixes. Prefer conservative style normalization over content rewriting.
5. Re-analyze the revised DOCX. If a final DOCX is produced, render and visually inspect it using the Documents skill workflow when available.

## Default Profile

Use `references/niu-undergrad-thesis.md` for the built-in NUIST undergraduate thesis rules.
Use `references/gbt7714-examples.md` for reference-list patterns and examples.
Use `assets/niu-undergrad-template.docx` as the default DOCX template source.

Rule priority:

1. Written rules from the thesis specification.
2. Actual styles and layout from the DOCX template.
3. Reference examples for GB/T 7714-2015 details.

## Scripts

- `scripts/extract_docx_style.py <docx>` prints section, margin, style, and sample paragraph metadata.
- `scripts/validate_thesis_format.py <docx> [--profile niu-undergrad-thesis]` prints JSON issues.

Keep script output machine-readable when possible. Do not rewrite thesis academic content unless the user explicitly asks for content editing.
