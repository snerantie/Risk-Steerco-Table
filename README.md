# Risk SteerCo — Action Tracker

PowerPoint templates and generator scripts for the Risk Steering Committee
action-tracking slide used by VFS Technology.

The tracker is designed for an exec audience: one landscape slide, single
table, colour-banded by workstream, with RAG / Trend / Exec Ask columns to
drive decisions rather than just report status.

## Workstreams covered

1. Technology Resilience & Operational Risk Management
2. Audit & Technology Assurance
3. Risk Framework, Governance & Monitoring
4. Policy & Compliance Management

## Contents

```
templates/
  Risk_SteerCo_Action_Tracker.pptx   # The exec-ready template slide
generators/
  build_steerco_tracker.py           # Script that generates the .pptx
```

## The template

Single landscape (16:9) slide containing one table with 9 columns:

| # | Workstream | Initiative / Action | Owner | RAG | Trend | Due | Commentary & Next Steps | Exec Ask |

- 16 pre-populated initiatives across the four workstreams.
- Header row in Vodafone red, workstream colour-banding on body rows.
- Legend at the bottom of the slide for RAG / Trend / Exec Ask.
- Owner / RAG / Trend / Due / Commentary / Exec Ask are left blank for
  exec input.

## How to use

1. Download `templates/Risk_SteerCo_Action_Tracker.pptx`.
2. Open in PowerPoint (or Keynote / Google Slides).
3. Fill in the blank columns before each SteerCo.
4. Save a dated copy per meeting, e.g. `Risk_SteerCo_YYYY-MM-DD.pptx`.

## Regenerating the template

The template is produced programmatically so structural changes stay in
version control.

```bash
pip install python-pptx
python generators/build_steerco_tracker.py
```

Edit the `ROWS` list in `generators/build_steerco_tracker.py` to add,
remove, or rename initiatives, then re-run to produce a fresh
`Risk_SteerCo_Action_Tracker.pptx`.
