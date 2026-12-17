# Examples

This folder is reserved for a small demonstration dataset and its expected outputs. It helps users validate their installation and serves as a regression test between versions.

## What belongs here

- `sample-data/` — one or two small images per supported format (`.czi`, `.nd`, `.lif`), plus, if possible, a trained Weka model/data pair (one subfolder containing a `classifier.model` and a `data.arff`).
- `expected-outputs/` — the Excel tables produced by the pipeline and the summary macro when run on the sample data.

## Before committing data

- Only publish images you own or are authorised to distribute (laboratory policy, consent, no patient-identifiable data).
- Keep the dataset small: a few images are enough.
