# Copilot Studio agent performance dashboard

A PowerShell report and local HTML dashboard for investigating agent health across accessible Power Platform environments. It combines discovered agent inventory with Dataverse conversation-transcript metrics to help administrators prioritize investigation, review errors, and decide whether an agent needs repair or redesign.

> **Preview / decision support:** Results depend on accessible environments, permissions, transcript availability, and the script's heuristic classifications. This is not a complete tenant inventory or a guarantee of business-outcome correctness. Validate findings against the source activity before taking action.

## Dashboard preview

![Illustrative dashboard with fictional data](docs/dashboard-example.png)

The screenshot uses **fictional data**, including illustrative scores and counts; it is not a customer report.

## Why use this?

- See discovered agents, statuses, and environment coverage together instead of investigating agents one at a time.
- Identify agents with failure signals and review the reported reasons and error codes.
- Compare sessionized results with raw transcript-row activity and use per-agent evidence files for follow-up.
- Use the findings to guide remediation, improve error handling, or consider re-architecting recurring failure paths; measure the effect in subsequent runs.

## How it works

1. The report queries Power Platform environment metadata, dynamically discovers Dataverse instance URLs and lists `bots` in accessible environments.
2. It queries Dataverse `conversationtranscripts` within the selected time window and associates rows using the bot lookup.
3. It parses transcript content, classifies outcomes, and produces session and activity metrics, reasons, scores, and evidence files.
4. The dashboard reads the resulting JSON, renders interactive filters, and displays the aggregate and per-agent views.

The collector uses live tenant data; it does not contain customer-specific environment or agent IDs. API paths, candidate field names, thresholds and scoring weights are fixed in the scripts. Optional monitor and component enrichment are disabled by default.

## Prerequisites and access

- Windows with PowerShell 7 (`pwsh`), internet access and a modern browser.
- Azure CLI (`az`) installed and signed in to the intended tenant. The launcher can attempt to install **Azure CLI only** using Windows `winget` when it is missing; package installation and tenant policy may require approval or elevation. Set `-AutoInstallPrerequisites:$false` to disable the attempt. Restart the terminal if `az` remains unavailable after installation.
- An Azure CLI account context. The script calls `az account show`; its current implementation can require an active subscription context.
- Power Platform permissions to enumerate the intended environments using the admin API and view their metadata.
- In **each** Dataverse environment, sufficient read privileges and data scope for the `bot` and `conversationtranscript` tables and relevant records. A missing `prvReadbot` privilege, for example, prevents bot inventory in that environment. Ask an administrator to grant a suitable least-privilege security role; exact permissions depend on the tenant and environment. Optional monitor or component APIs may require additional access.

The tool uses the signed-in account's access; it does not grant permissions. A visible environment without a discoverable Dataverse instance URL cannot be queried through this collector.

## Quick start

1. Download the three `.ps1` files in this repository to the same folder and open PowerShell 7 there.
2. Sign in to the correct tenant and choose an available subscription context if required:

   ```powershell
   az login --tenant <tenant-id>
   az account set --subscription <subscription-id-or-name>
   ```

3. Generate a 30-day report:

   ```powershell
   .\Start-PowerPlatformAgentDashboard.ps1 -Range 30d -IncludeAllAgents
   ```

The launcher opens the HTML dashboard by default. Change the range to `7d` or `90d`, or disable opening the browser:

```powershell
.\Start-PowerPlatformAgentDashboard.ps1 -Range 90d -IncludeAllAgents -AutoOpen:$false
```

For a selected environment, use its ID, not its display name:

```powershell
.\Start-PowerPlatformAgentDashboard.ps1 -Range 30d -EnvironmentIds '<environment-id>'
```

Enable the optional, potentially slower integrations with `-IncludeMonitorAnalytics` and/or `-IncludeComponents`. Their availability is tenant- and permission-dependent. The agent table defaults to the **Standard** type filter; select **All types** to include GHCP rows. The dashboard labels `CLIAgent` as GHCP and other returned types as Standard.

### Outputs

Files are written next to the scripts, using the default prefix `powerplatform-agent-report`; use `-OutputPrefix` to change it.

| Output | Contents |
| --- | --- |
| `*-dashboard.html` | Local interactive dashboard; embeds report data. |
| `.json` and `.csv` | Full per-agent report. |
| `.session-report.json` / `.csv` | Session-oriented fields. |
| `.activity-report.json` / `.csv` | Activity-oriented fields. |
| `.debug.json` | Collection stages, access failures and diagnostic details. |
| `.artifacts\\` | Per-agent activity evidence JSON/CSV when available. |
| `*-dashboard.low-perf-evidence.csv` | Summary of agents classified low performing. |

These files can contain sensitive tenant, agent, error and conversation-derived information. Store and share them according to your organization's policies; do not commit real reports, screenshots, tokens, credentials or evidence to a public repository. `.gitignore` excludes common generated output formats, but it is not a substitute for reviewing every staged file.

## Metrics and classification

All metrics apply to the selected report window and accessible data. Session figures are deduplicated by a derived conversation key and exclude rows marked as design mode. Activity figures are generally raw transcript-row counts, including design mode; they are not necessarily individual tool invocations. Monitor-derived totals may be used as a fallback when enabled and transcript activity totals are unavailable. Therefore, the two views and other Copilot Studio analytics may not match.

For the session metrics, **decided runs** = completed + terminal failures + partial failures + inferred failures. The success and failure rates use decided runs as the denominator; session unresolved rate uses total session runs. Activity success/failure use decided activity rows; activity unresolved uses total activity rows. These are implementation definitions, not platform-wide service-level objectives.

### Low-performing decision

The default minimum is **three decided session runs**. With sufficient volume, an agent is marked low performing if either:

1. A dominant top error has at least **5 occurrences** and a calculated share of at least **20%** of failed plus partial-failed activity rows (denominator at least 1); or
2. At least one **session risk** and at least one **activity risk** are present.

| Signal | Default breach condition |
| --- | --- |
| Session risk | Success rate < 50%, failure rate >= 30%, or unresolved rate >= 30%. |
| Activity risk | Failure rate >= 35% with >= 3 decided activity rows; or unresolved rate >= 30% or no-user-turn rate >= 25% with >= 3 total activity rows. |

Cycle-time signals add context and can contribute to the risk score and Monitor status, but **latency alone does not classify an agent as low performing**. `Reason` lists detected signals; it is not proof of root cause.

### LowPerfScore

This is a weighted risk indicator, not a percentage of accuracy. Higher values indicate larger normalized threshold breaches. For a high-is-bad measure, the normalized breach is `min(1, max(0, (actual - threshold) / threshold))`; for success, it is `min(1, max(0, (threshold - actual) / threshold))`. Each normalized value is multiplied by its weight:

| Measure | Threshold | Weight |
| --- | ---: | ---: |
| Session success, lower is worse | 50% | 25 |
| Session failure | 30% | 20 |
| Session unresolved | 30% | 12 |
| Activity failure | 35% | 12 |
| Activity unresolved | 30% | 8 |
| Activity no-user-turn | 25% | 5 |
| Average cycle time | 120 seconds | 7 |
| Maximum cycle time | 300 seconds | 6 |
| Estimated total cycle time (`UserSec`) | 1,800 seconds | 5 |

The sum is rounded to two decimals. A dominant top error adds 10 points, capped at 100. At the exact threshold, a breach can trigger a rule while its normalized score contribution is zero. Score alone does **not** determine the LowPerforming status. `UserSec` is an estimate calculated as average cycle seconds multiplied by session runs, not measured per-user time.

### StandardHarnessScore

This separate candidate score adds 30 points for minimum session volume, 30 for success >= 90% (or 20 for >= 80%), 20 for failure <= 10%, 10 for unresolved <= 20%, and 20 for a positive average cycle time <= 120 seconds. Its theoretical maximum is **110**. A good candidate requires a score >= 70 and the reason `healthy`. It is not the LowPerfScore.

### Statuses

- **LowPerforming:** meets the quality-risk decision above.
- **Monitor:** risk or latency signal exists, or healthy thresholds are not met.
- **Healthy:** no identified risk and default healthy thresholds are met (success >= 70%, failure < 15%).
- **LowVolume / NotScored:** too few or no decided session outcomes.
- **NoTelemetry:** no session runs were available to the status logic; activity rows can still exist.

The default minimum volume is configurable in the collector, but the dashboard status logic also contains fixed thresholds. Counts and classifications should be checked against the actual data rather than assumed complete.

## Known limitations and troubleshooting

- **Missing environments or agents:** Environment discovery and Dataverse access are permission-scoped. Review `.debug.json` for unavailable URLs, authorization errors and transcript retrieval failures. Coverage rows can show zero or `NoTelemetry` for inaccessible data; this does not prove that the environment has no agents or usage.
- **Different counts from another app:** This report primarily reads Dataverse `conversationtranscripts`. Other activity/analytics pipelines, retention periods, access scopes and session definitions can produce different counts. A zero here does not establish zero usage elsewhere.
- **Failed-step attribution:** Tool/step names are inferred from transcript fields or text and may reflect a different step in the same transcript. Confirm the failed step and error in Copilot Studio activity before acting; a highlighted name is not proof of causation.
- **Errors and counts:** Extraction and aggregation are heuristic; the dashboard shows up to ten reported error codes and may not capture every error or occurrence.
- **Dashboard labels:** Some displayed labels are approximations: `Scored runs` can use total runs rather than decided runs, and displayed failed counts may include partial failures also shown separately. Use the exported fields and their definitions when reconciling counts.
- **Custom date range:** The scripts expose `-Range custom`, but the current nullable date handling can fail under strict mode. Use `7d`, `30d`, or `90d` until this is corrected.
- **Optional integrations:** Monitor and component calls are best effort and can be unavailable or slower. Verify their status and diagnostics rather than assuming they were used.

## Repository contents

| File | Purpose |
| --- | --- |
| `Start-PowerPlatformAgentDashboard.ps1` | Runs collection and dashboard generation. |
| `Get-PowerPlatformAgentReport.ps1` | Discovers environments and agents, collects telemetry, calculates metrics and writes reports. |
| `Show-PowerPlatformAgentDashboard.ps1` | Builds the local HTML dashboard from report JSON. |
| `docs/dashboard-example.png` | Fictional dashboard preview. |

## Before publishing to GitHub

Review the staged files, image and repository visibility. Do not upload generated reports or live customer screenshots without authorization. Create a repository through your organization's approved GitHub process, then from this folder use the remote URL provided by GitHub:

```powershell
git init
git add .gitignore README.md docs\dashboard-example.png *.ps1
git status
git diff --cached
git commit -m "Add agent performance dashboard"
git branch -M main
git remote add origin <repository-url>
git push -u origin main
```

Review your organization's security, licensing and publication requirements before pushing. No license is included; add one only after the owner chooses and approves it.
