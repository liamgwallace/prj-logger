# PRJ Logger Setup

This project is a Google Apps Script solution that watches Gmail and Drive for project activity, writes logs to a Google Sheet, and can optionally summarize content with AI providers.

## What To Create

Create these pieces before running anything:

1. A Google Apps Script project.
2. A Google Sheet that will act as the master log workbook.
3. Two tabs in that sheet:
   `Projects`
   `Logs`
4. These Apps Script files in the project:
   `EmailWatcher.gs`
   `FolderWatcher.gs`
   `ProjectProcessor.gs`
   `ServiceIntegrationTests.gs`

## Sheet Structure

The `Projects` tab is read by `loadProjects()` in [ProjectProcessor.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ProjectProcessor.gs#L102).

Create row 1 with these headers:

| Column | Header |
| --- | --- |
| A | Code |
| B | Name |
| C | Description |
| D | Root Folder URL |
| E | Attach Folder URL |
| F | Meeting Folder URL |

Notes:

- `Code` must match `PRJ-000` style values like `PRJ-123`.
- `Root Folder URL` is required for file scanning.
- `Attach Folder URL` is optional, but needed if you want email attachments copied into Drive.
- `Meeting Folder URL` is optional and is used to distinguish meeting docs from normal project files.

The `Logs` tab is written by `appendLogRow()` and `overwriteLogRow()` in [ProjectProcessor.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ProjectProcessor.gs#L156).

Create row 1 with these headers:

| Column | Header |
| --- | --- |
| A | Timestamp |
| B | Project Code |
| C | Source Type |
| D | Item ID |
| E | Thread ID |
| F | Title |
| G | Date |
| H | Participants |
| I | From |
| J | To |
| K | Summary |
| L | Decisions |
| M | Actions |
| N | Attachments |
| O | Link |

## Code Configuration

Update `MASTER_SHEET_ID` in [ProjectProcessor.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ProjectProcessor.gs#L7) with the ID of the Google Sheet you created.

If you want filename-based routing from a shared Meeting Notes Monitor Folder into project meeting folders, also set `MONITOR_FOLDER_ID` in [ProjectProcessor.gs](/C:/Users/liam.wallace_supercr/code/PRJ Logger/ProjectProcessor.gs).

Current AI provider settings are defined in `ProjectProcessor.gs`.

- Gemini base URL: `https://generativelanguage.googleapis.com/v1beta`
- Groq base URL: `https://api.groq.com/openai/v1`

## Script Properties

Set these in Apps Script under Project Settings -> Script Properties.

Required for normal operation:

| Property | Required | Purpose |
| --- | --- | --- |
| `AI_GEMINI_API_KEY` | If Gemini is enabled | Gemini API key |
| `AI_GROQ_API_KEY` | If Groq is enabled | Groq API key |

Owner email, monitor folder ID, and feature flags are set directly in [ProjectProcessor.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ProjectProcessor.gs).

Feature flags in `SETTINGS`:

- `EMAIL_SCAN_ENABLED`
- `AI_PROCESSING_ENABLED`
- `PROJECT_FOLDER_SCAN_ENABLED`
- `MONITOR_FOLDER_SCAN_ENABLED`

When `MONITOR_FOLDER_SCAN_ENABLED` is `true`, the script scans the Meeting Notes Monitor Folder in `MONITOR_FOLDER_ID` for new or updated files and moves files containing a `PRJ-123` style code in the filename into the matching project's meeting folder.

Required for live integration tests:

| Value | Required | Purpose |
| --- | --- | --- |
| `SERVICE_TEST_CONFIG.projectCode` | Yes | A project code that exists in email subjects, for example `PRJ-123` |
| `SERVICE_TEST_CONFIG.watchFolderId` | Yes | Drive folder ID used for folder scan testing |
| `SERVICE_TEST_CONFIG.attachFolderId` | No | Existing folder ID for attachment-save tests |
| `SERVICE_TEST_CONFIG.emailLookbackDays` | No | Defaults to `30` |

Set these directly in [ServiceIntegrationTests.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ServiceIntegrationTests.gs) before running `runServiceIntegrationReport()`.

## Useful Setup Helpers

These helper functions already exist in [ProjectProcessor.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ProjectProcessor.gs):

- `registerAiApiKeyProperties()` creates the `AI_GEMINI_API_KEY` and `AI_GROQ_API_KEY` script properties
- `storeGeminiApiKey()` opens an input box and stores `AI_GEMINI_API_KEY` when a UI is available
- `storeGroqApiKey()` opens an input box and stores `AI_GROQ_API_KEY` when a UI is available
- `storeApiKey('Gemini', 'your-api-key')` stores `AI_GEMINI_API_KEY`
- `storeApiKey('Groq', 'your-api-key')` stores `AI_GROQ_API_KEY`
- `installTrigger()` installs the time-driven trigger for `runProjectProcessor()`

## Recommended First Run Order

Run things in this order:

1. Paste the `.gs` files into a new Apps Script project.
2. Create the Google Sheet and the `Projects` and `Logs` tabs.
3. Update `MASTER_SHEET_ID`.
4. Add at least one row to `Projects`.
5. If using AI and you are not in a spreadsheet-bound project, run `registerAiApiKeyProperties()` and then set the values manually in Script Properties.
6. Authorize the script when Apps Script prompts you.
7. Run `runServiceIntegrationReport()` to verify Gmail, Drive, attachment saving, and sheet writes.
8. Run `runProjectProcessor()` once manually.
9. Review the `Logs` tab to confirm rows were written as expected.
10. Run `installTrigger()` once you are happy with the manual run.

## What To Run First

If you want the safest first execution path, use this sequence:

1. `runServiceIntegrationReport()`
2. `runProjectProcessor()`

That validates the Google services wiring before enabling scheduled runs.

## Expected Behavior

`runProjectProcessor()` will:

- Load projects from the `Projects` tab
- Scan the Meeting Notes Monitor Folder and move matching files into project meeting folders
- Poll Gmail for threads with the project code in the subject
- Scan Drive for changed files under each project root folder, including files already in the project meeting folder
- Write activity rows into the `Logs` tab
- Store checkpoints and watcher state in script properties

## Common Failure Points

- `MASTER_SHEET_ID` still has the placeholder value.
- The `Projects` or `Logs` tab does not exist.
- A project code does not match the `PRJ-123` format.
- A Drive folder URL is missing or not a folder URL.
- `SETTINGS.OWNER_EMAIL` in [ProjectProcessor.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ProjectProcessor.gs) is wrong.
- `MONITOR_FOLDER_ID` is blank while `SETTINGS.MONITOR_FOLDER_SCAN_ENABLED` is `true`.
- `AI_GEMINI_API_KEY` or `AI_GROQ_API_KEY` is missing while the corresponding provider is enabled.
- `SERVICE_TEST_CONFIG` in [ServiceIntegrationTests.gs](/C:/Users/liam.wallace_supercr/code/PRJ%20Logger/ServiceIntegrationTests.gs) is missing required values.

## Main Entry Points

- `runServiceIntegrationReport()` for live validation
- `runProjectProcessor()` for the actual processing run
- `installTrigger()` to schedule recurring runs
