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

Files will be added via pull request. See open / merged PRs for the latest
template and generator script.

## How to use

1. Download the latest `Risk_SteerCo_Action_Tracker.pptx` from this repo.
2. Open in PowerPoint (or Keynote / Google Slides).
3. Fill in the blank columns (Owner, RAG, Trend, Due, Commentary, Exec Ask)
   before each SteerCo.
4. Save a dated copy per meeting, e.g. `Risk_SteerCo_YYYY-MM-DD.pptx`.

## Regenerating the template

The template is produced programmatically so structural changes stay in
version control. See `generators/build_steerco_tracker.py` (added in the
initial PR).
