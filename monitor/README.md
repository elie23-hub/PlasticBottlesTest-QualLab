# Plastic Bottles Test — progress dashboard

Live page that reads the four Kobo panel forms and tracks progress toward 80 completed interviews (20 per panel).

A completed interview is a submission that reached Q16 of the second pair. Screener terminations are counted separately and are not included in the quota percentages.

## Start

From this folder:

```bash
python app.py
```

Open http://127.0.0.1:8767

The page loads on open. Use **Refresh from Kobo** to pull immediately. **Export CSV** downloads panel progress and quota counts.

Put the Kobo API token in `.env`:

```
KOBO_TOKEN=your_token
KOBO_BASE=https://kf.kobotoolbox.org
```

The browser never receives the token.

## Deploy on Vercel

Import the repository in Vercel. The framework is already set to Flask.

Add one environment variable in the Vercel project settings:

- `KOBO_TOKEN` — the Kobo API token

The four form IDs are already set in the dashboard. Do not put the token in the repository. After the variable is saved, redeploy.

## Quotas shown per panel

- S3 Gender
- S4 Age
- S5 Nationality
- S6 City
- S10a Nova consumption, among respondents who answered S10a
