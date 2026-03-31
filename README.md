# PRJ Logger

Apps Script automation for logging project-related emails, files, and meeting notes into a master spreadsheet.

## What it does

- Scans Gmail threads for project codes and labels
- Summarizes email threads with AI
- Logs project activity into a master sheet
- Tracks files and meeting notes from Drive folders

## Files

- `ProjectProcessor.gs` - main orchestration and sheet logging
- `EmailWatcher.gs` - Gmail search helpers
- `AiService.gs` - AI provider integration and normalization
- `FolderWatcher.gs` - Drive folder change detection
- `GmailLabelManager.gs` - project label management
- `ServiceIntegrationTests.gs` - live integration checks

## Setup

1. Open the Apps Script project.
2. Set the script properties for your AI provider keys.
3. Update `SETTINGS` in `ProjectProcessor.gs` with your sheet and folder IDs.
4. Run the processor or the integration tests.

## Notes

- This project expects a master Google Sheet with a `Projects` tab and a `Logs` tab.
- The AI output is normalized into plain text before being written to the sheet.
