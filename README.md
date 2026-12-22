# Plastic Bottles Test — QualLab

Kobo scripts and live interview dashboard for the 330 ml / 550 ml plastic bottle test.

## Folders

- `Questionnaire` — source questionnaire
- `Script` — four panel XLSForms
- `monitor` — field dashboard

## Dashboard locally

```bash
cd monitor
python app.py
```

Open http://127.0.0.1:8767

## Deploy on Vercel

Import this repository in Vercel. The framework is Flask.

Add one environment variable in the Vercel project settings:

- `KOBO_TOKEN` — the Kobo API token

Do not put the token in the repository. After the variable is saved, redeploy.
