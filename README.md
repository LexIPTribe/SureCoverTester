# SureCover Tester

A Windows demo app that generates fictional flight delay claim documents and prepares an email in classic Outlook for review.

## Requirements

- Windows with Windows PowerShell 5.1 (built into Windows 10 and 11)
- Any mail app. Classic Outlook works best: the app fills in the email for you. Without it (for example, with new Outlook), the app saves the email as `email.eml` with the attachments and opens it in your default mail app.

## Run

If you downloaded a ZIP, right-click it, choose **Extract All...**, and run the app from the extracted folder. Then double-click `Start SureCover Tester.bat`. The app opens a form with randomized fictional test data. Choose a scenario, edit the fields as needed, and select **Generate + email** to create sample documents and open a prefilled message in Outlook.

Tick **Add frustration and urgency to email** to add a frustrated, please-hurry paragraph to the email body. SureCover then flags the claim as **Urgent**.

The app saves generated files under `Documents\SureCover tests`. Use **Generate files only** if you do not want to open an email. The **Send immediately (skip review)** option is off by default; leave it off to review the message in Outlook before sending.

If the Documents folder can't be written to (for example, it is blocked by Controlled Folder Access), the files go to `%LOCALAPPDATA%\SureCover tests` instead. The status line at the bottom of the window shows where the files went and which way the email will be sent.

## Troubleshooting

Errors are never silent. Problems after the window opens show a message box. If the app can't start at all, Notepad opens `%TEMP%\SureCoverTester.log` with the reason, for example, an IT policy that blocks PowerShell scripts. Send that log to whoever maintains the tester.

**Send immediately** needs classic Outlook. If Outlook was closed, the app starts it in the background and pushes the Outbox. Check the Outbox if a message doesn't arrive.

All generated documents are marked as fictional demonstration data. Do not enter real claimant or policy information into public demos.
