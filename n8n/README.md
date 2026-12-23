# TNLD n8n automation

These files define the L1 n8n workflows for the TNLD daily Excel automation. They call the repository worker CLI only; they do not contain workbook paths, customer data, tokens, or credentials.

## Files

- `tnld-daily-workflow.json` — workflow **TNLD Daily Auto**.
- `tnld-error-workflow.json` — workflow **TNLD Error Notifications**.

## Prerequisites

1. Install n8n locally on the Windows PC that has Python, Excel, and the TNLD worker directory (tested locally with n8n 1.123.111 on Node 22). Keep n8n bound to localhost; do not expose port 5678 directly to the internet.
2. Confirm the worker can run from the PC with:

   ```powershell
   python "$env:TNLD_AUTO_DIR\worker\tnld_auto.py" precheck --json
   ```

   It must print one JSON object using the contract in `docs/INTERFACES.md` section 9.
3. Set the environment variables for the n8n process before starting or restarting n8n:

   - `TNLD_AUTO_DIR` — absolute path to the TNLD automation repository directory. The workflow builds the worker path as `TNLD_AUTO_DIR/worker/tnld_auto.py`; use a Windows path such as `C:\TNLD\tnld-automation`.
   - `TNLD_CONFIG` — optional, read by the worker itself: absolute path to the `config.json` to use. Leave unset to use `<TNLD_AUTO_DIR>/config.json` (live). Point it at a shadow/replay `config.json` while testing so the schedule and webhook never touch live workbooks.
   - `TNLD_WEBHOOK_TOKEN` — a long random token used only to authorize the manual webhook. Do not put its value in this repository or in an exported workflow.
   - `TNLD_TELEGRAM_BOT_TOKEN` — optional, reserved for a future Telegram node; not used by the supplied workflows.
   - `TNLD_TELEGRAM_CHAT_ID` — optional, reserved for a future Telegram node; not used by the supplied workflows.

   Example PowerShell setup for the current shell (replace the placeholders locally, never commit them):

   ```powershell
   $env:TNLD_AUTO_DIR = 'C:\TNLD\tnld-automation'
   $env:TNLD_WEBHOOK_TOKEN = '<generate-and-store-locally>'
   # Optional only:
   # $env:TNLD_TELEGRAM_BOT_TOKEN = '<local-secret>'
   # $env:TNLD_TELEGRAM_CHAT_ID = '<local-chat-id>'
   ```

## Import and configure

1. Open n8n and import `n8n/tnld-daily-workflow.json` from **Workflows → Import from File**.
2. Import `n8n/tnld-error-workflow.json` as a second workflow.
3. In the main workflow, confirm the workflow timezone is `Asia/Vientiane` and the Schedule Trigger is `40 17 * * *` (17:40 every day).
4. In the main workflow settings, select **TNLD Error Notifications** as the Error Workflow. n8n stores the workflow ID there, and the error workflow itself does not need to be activated. Older imports kept the name as text; if errors never reach the error workflow, re-select it in the UI or set `settings.errorWorkflow` to the error workflow's ID.
5. The main workflow's Webhook node must keep its `webhookId` (already in the JSON). Without it n8n registers the webhook under a workflow-scoped path and `POST /webhook/tnld-run` returns 404 even when the workflow is active. Older imports made before this fix need a fresh import or a manual check.
6. Activate the main workflow only after the local worker precheck is understood. While testing, keep `TNLD_CONFIG` pointed at a shadow/replay config so writes stay on disposable workbook copies.

## Trigger and safety behavior

The Schedule Trigger runs at 17:40 Asia/Vientiane. n8n does not replay a missed Schedule Trigger execution after downtime; the workflow therefore includes a catch-up note and the owner can use the authenticated webhook or the n8n manual trigger after the PC/n8n service returns.

The Manual Trigger starts the same precheck path without a webhook token. The Webhook node accepts `POST /webhook/tnld-run`; `Check Webhook Token` compares the request header `x-tnld-token` with the process environment value `TNLD_WEBHOOK_TOKEN`. The token is never hardcoded. Invalid tokens receive HTTP 401; valid webhook requests receive HTTP 202 and start the same precheck path.

The worker command is run with the environment-based path:

```text
python "{{$env.TNLD_AUTO_DIR}}/worker/tnld_auto.py" precheck --json
```

The Code node parses stdout with `JSON.parse` and converts invalid stdout into `status: error` rather than guessing. The status switch routes `ok` to `run --json`, then `verify --json`; `no_new` logs a quiet no-new-data result; `flag` and `locked` log actionable warnings without writing the workbook; `error` and unknown statuses log errors. Execute Command nodes retry twice where useful and send command failures to the error branch.

Log nodes append JSON Lines to `%TNLD_AUTO_DIR%\logs\n8n-tnld.log`. The separate error workflow appends failures to `%TNLD_AUTO_DIR%\logs\n8n-tnld-error.log`. Telegram is intentionally a disabled placeholder; enabling it requires a separately configured n8n Telegram node and local environment/credential handling.

## Authenticated webhook test

Run this from a machine that can reach the local n8n instance. Use the real token only in the local shell:

```powershell
$headers = @{ 'x-tnld-token' = $env:TNLD_WEBHOOK_TOKEN }
Invoke-RestMethod -Method Post -Uri 'http://127.0.0.1:5678/webhook/tnld-run' -Headers $headers -ContentType 'application/json' -Body '{}'
```

A valid request should return HTTP 202 with `accepted: true`. An invalid or missing token should return HTTP 401. The webhook is only safe to call when n8n is reachable through a protected local network or an approved authenticated tunnel; never remove the token check.

## Activation checklist

Before activation, verify that `TNLD_AUTO_DIR` points to the intended local worker, the worker precheck returns valid JSON, Excel is closed or saved, the log directory is writable, the error workflow is selected in the main workflow settings, and the webhook test returns the expected status. Activate the error workflow first, then the main workflow. Do not activate this workflow against live workbooks until the owner has completed the local shadow-run/acceptance process.

### n8n service account and webhook shell

The Windows account running the n8n service must have `python.exe` on its `PATH` (or the workflow command must be changed locally to an absolute Python path). Restart the n8n service after changing environment variables so the service account receives `TNLD_AUTO_DIR` and `TNLD_WEBHOOK_TOKEN`.

The equivalent `curl.exe` test is:

```powershell
curl.exe -i -X POST "http://127.0.0.1:5678/webhook/tnld-run" -H "Content-Type: application/json" -H "x-tnld-token: $env:TNLD_WEBHOOK_TOKEN" --data "{}"
```

The workflow uses Windows `cmd` exit normalization (`& exit /b 0`) so the worker's JSON stdout is parsed even when its contractually expected exit code is 1. Run output is parsed and gated on `ok`/`status` before verify; verify output is separately gated on `ok` and an empty error list before success notification. Log branches use PowerShell Execute Command nodes, avoiding Code-node filesystem builtins and Node task-runner restrictions.
