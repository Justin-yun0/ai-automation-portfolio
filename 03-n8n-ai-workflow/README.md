# 3. AI inbox triage with n8n + Claude

An importable n8n workflow that reads every incoming email with Claude, logs one row per email to Google Sheets, and posts to Slack only when a person needs to act. Failed AI calls are retried and still logged, so no email is lost.

![Workflow cover](../images/p3_cover.png)

## What it does

1. **New email (webhook):** receives an email as JSON from a forwarding service, a form or an n8n Gmail/IMAP trigger.
2. **Clean email:** trims the body and caps it at 4,000 characters to keep AI cost predictable.
3. **Claude: classify & extract:** one prompt, strict JSON back: category, priority, confidence, summary, company, contact, reference, amount, currency, due date and next action. Retries 3 times.
4. **Check AI answer:** parses and validates the reply. Unknown categories, confidence under 0.7, an invoice without an amount or a missing summary mark the row **REVIEW**.
5. **Log failed AI call:** if Claude still fails after 3 tries, the email is logged as **ERROR** instead of disappearing.
6. **Append to Google Sheet:** one row per email via the Sheets `values.append` API.
7. **Needs an alert? → Post to Slack:** high priority, REVIEW and ERROR rows send one short Slack message with the summary and the next step.

![Workflow](../images/p3_workflow.png)

## Demo run (real n8n, stand-in services)

Run on n8n 2.49.9 on 14 Dec 2026 with the 8 fictional emails in [`sample_data/emails.json`](sample_data/emails.json):

| Result | Count |
|---|---|
| Executions | 8 of 8 succeeded |
| Rows logged | 8 (6 OK, 1 REVIEW, 1 ERROR) |
| Slack alerts | 4 (urgent complaint, large sales lead, unclear email, AI outage) |
| AI retries | 3 calls for the outage email, then the fallback row |

Outputs are in [`demo_run/`](demo_run/): `sheet_log.csv` (the sheet rows), `slack_messages.jsonl` (the alerts), `executions.json` (per-node timings and item counts from n8n) and `requests.jsonl` (every outside call the workflow made).

![What the team sees](../images/p3_results.png)

**What was real and what was a stand-in.** The workflow ran in a real n8n instance and made real HTTP calls. No API keys were used, so the three outside services were replaced by [`stand_in/server.py`](stand_in/server.py), a small local server that speaks the same request and response formats as the Claude Messages API, Google Sheets `values.append` and a Slack incoming webhook. Claude's answers for the 8 emails ([`stand_in/ai_answers.json`](stand_in/ai_answers.json)) were written by Claude from the workflow's prompt ahead of time and replayed by the stand-in. Email E-1008 is answered with HTTP 529 (overloaded) on purpose to show the retry and fallback path. The images are drawn from the workflow file and these run outputs.

## Run it yourself

```bash
# 1. stand-in for Claude, Sheets and Slack (port 8787)
python stand_in/server.py stand_in/ai_answers.json demo_run_local

# 2. a copy of the workflow pointed at the stand-in
python run_demo.py prepare workflow/inbox-triage.json demo-local.json

# 3. n8n 2.x (tested on 2.49.9 with Node 24)
N8N_BLOCK_ENV_ACCESS_IN_NODE=false ANTHROPIC_API_KEY=demo-not-a-real-key npx n8n
#    then import demo-local.json in the editor and publish (activate) it

# 4. send the 8 sample emails
python run_demo.py send sample_data/emails.json http://localhost:5678/webhook/inbox-triage
```

## Going live

Import [`workflow/inbox-triage.json`](workflow/inbox-triage.json) and change only the **Config** node and two credentials:

| Setting | Where |
|---|---|
| `ANTHROPIC_API_KEY` | environment variable of your n8n instance (or swap the header for an n8n Header Auth credential) |
| `model` | Config node, default `claude-haiku-5-5` for low cost per email |
| `sheet_id`, `sheet_range` | Config node; first row of the sheet holds the 15 column headers from `demo_run/sheet_log.csv` |
| Google sign-in | pick your Google Sheets OAuth2 credential on **Append to Google Sheet** |
| `slack_webhook_url` | Config node, a Slack incoming webhook for the alerts channel |
| Email source | replace the webhook with n8n's Gmail or IMAP trigger, or keep it for a forwarding service |

The prompt lives in the **Build AI request** node, and the checks in **Check AI answer**, so both can be tuned per client with test emails.
