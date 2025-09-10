# Gmail Unsubscribe Scanner

This Google Apps Script scans your Gmail inbox for messages that include a clear unsubscribe path, either via headers (`List-Unsubscribe`) or visible links in the email body. It lists those messages in a Google Sheet to help you quickly identify and unsubscribe from unwanted emails.

## Why this script exists

Unsubscribing from marketing emails can be tedious. Gmail often hides unsubscribe options, and clicking through each email manually takes time.

This script was created to:

- Scan recent emails in your inbox
- Extract unsubscribe links from headers and message content
- List them in a structured spreadsheet
- Let you manually review and open unsubscribe links with a single click

## Features

- Scan inbox messages from the past X days (you choose the range when you run the script)
- Outputs to a sheet named "Unsub Scan"
- Detects:
  - `List-Unsubscribe` headers
  - Links containing unsubscribe-related keywords in the message body
  - Anchor tags with "Unsubscribe" in the link text
- Adds a checkbox column to let you select which links to open
- Opens selected unsubscribe links in new browser tabs

## Output Columns

| Column | Description |
|--------|-------------|
| A | First Unsubscribe Link (clickable "Open" link) |
| B | Run (checkbox) |
| C | Date of the email |
| D | From |
| E | Subject |
| F | Gmail Thread ID |
| G | Gmail Message ID |
| H | List-Unsubscribe (header) |
| I | In-body Unsubscribe Links (all) |

## How to Install and Use

1. Open a new or existing Google Sheet
2. Go to `Extensions` > `Apps Script`
3. Paste in the contents of `Code.gs` (and `renderOpenLinks()` if separate)
4. Save the script project
5. Close the Apps Script editor and reload the sheet
6. Use the new "Unsub Tools" menu that appears at the top

### Usage

- Select "Scan Inbox" from the menu. You'll be prompted to enter how many days back to scan. Default is 1 day.
- The script will scan Gmail and populate the "Unsub Scan" sheet with messages that contain unsubscribe paths.
- Check the boxes in the "Run" column for the links you want to act on.
- Select "Run Checked" from the menu to open those links in new browser tabs.

## Limitations

- This script does not unsubscribe you automatically
- Some unsubscribe pages may require manual confirmation
- Gmail limits how many messages can be scanned per execution
- Browser popup blockers may prevent tabs from opening automatically. If so, use the manual link list in the dialog.

## License

This project is licensed under the MIT License. See the [LICENSE](./LICENSE) file for details.

## Author

Gustaf Sandmark  
Sonoma, California  
