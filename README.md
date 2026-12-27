# EmailWithAttachedFile


###  EmailWithAttachedFile only works with Microsoft 365 / Exchange Online.

EmailWithAttachedFile sends personalized emails with unique file attachments to multiple recipients from a CSV list using Microsoft 365 / Exchange Online SMTP with OAuth 2.0 (MSAL).  
## Background

While this program was created to work alongside **DonorStatement** (which generates per-donor PDF tax receipts and a CSV manifest), it works with any CSV file of the correct format. Each row in the CSV specifies a recipient name, email address(es), and attachment file, and the message body is generated from a plain-text template.

---

## Requirements

- **OS:** Windows (x64)
- **Runtime:** .NET 10 Desktop Runtime (Windows)
- **Email Account:** A Microsoft 365 / Exchange Online mailbox with **SMTP AUTH** enabled
- **Microsoft Entra ID (Azure AD) App Registration:** A `Client ID` and `Tenant ID` configured for public client OAuth 2.0 (see [Getting a Client ID and Tenant ID](#getting-a-client-id-and-tenant-id))

### Third-Party Libraries

| Package | Purpose | License |
| --- | --- | --- |
| [MailKit](https://www.nuget.org/packages/MailKit) | SMTP client and OAuth 2.0 SASL authentication | MIT |
| [MimeKit](https://www.nuget.org/packages/MimeKit) | MIME message and attachment construction | MIT |
| [Microsoft.Identity.Client (MSAL.NET)](https://www.nuget.org/packages/Microsoft.Identity.Client) | OAuth 2.0 interactive & silent token acquisition | MIT |
| [System.Security.Cryptography.ProtectedData](https://www.nuget.org/packages/System.Security.Cryptography.ProtectedData) | Windows DPAPI encryption for the local token cache | MIT |

---

## Getting a Client ID and Tenant ID

Because Microsoft 365 deprecates basic (password) authentication for SMTP, **EmailWithAttachedFile** authenticates via OAuth 2.0 using Microsoft Entra ID.

1. Sign in to the [Microsoft Entra admin center](https://entra.microsoft.com/) (or Azure Portal → **Microsoft Entra ID**).
2. Go to **Identity** → **Applications** → **App registrations** → **New registration**.
3. Enter a name (e.g., `EmailWithAttachedFile`).
4. Under **Supported account types**, choose **Accounts in this organizational directory only (Single tenant)** (or multi-tenant if needed).
5. Under **Redirect URI**, select **Public client/native (mobile & desktop)** and enter:
   ```text
   http://localhost
   ```
6. Click **Register**.
7. On the app's **Overview** page, copy:
   - **Application (client) ID** → paste into **Client ID** in the app.
   - **Directory (tenant) ID** → paste into **Tenant ID** in the app.
8. Go to **API permissions** → **Add a permission** → **APIs my organization uses** → search for **Office 365 Exchange Online** (or **Microsoft Graph** / Exchange resources depending on tenant) → **Delegated permissions**, and add:
   - `https://outlook.office.com/SMTP.Send` (`SMTP.Send`)
   - `offline_access`
   *(Grant admin consent if your organization requires it.)*
9. Ensure **SMTP AUTH** is enabled for the sending mailbox in the Microsoft 365 Admin Center (**Users** → **Active users** → select user → **Mail** → **Manage email apps** → check **Authenticated SMTP**).

---

## How to Use the Program

1. Launch **EmailWithAttachedFile**.
2. Fill in the fields on the main window:
   - **From Email Addr:** The Microsoft 365 email address used as the sender (`From`) and OAuth login hint.
   - **Mail Subject:** Subject line for all outgoing emails.
   - **Tenant ID:** Your Microsoft Entra Directory (tenant) ID.
   - **Client ID:** Your Microsoft Entra Application (client) ID.
   - **Message Template:** Path to the plain-text `.txt` email body template (click the button to browse).
   - **Input File:** Path to the `.csv` recipient list (click the button to browse).
3. Click **Start** to begin sending.
   - **First-run sign-in:** Your default web browser opens to sign in with your Microsoft 365 account and consent to `SMTP.Send`. After sign-in, the token is cached locally using Windows DPAPI encryption at:
     ```text
     %LocalAppData%\EmailWithAttachedFile\msal_cache.dat
     ```
     Subsequent runs refresh the token silently without prompting unless the refresh token expires or is revoked.
   - **Rate limiting & retries:** Messages are sent over a single reused SMTP connection, paced at **~2.15 seconds per email** to stay under Microsoft 365's 30 messages/minute limit. Transient `4xx` throttling responses wait 6 seconds and retry once.
4. Click **Stop** at any time to cancel the remaining emails immediately (including during rate-limit/retry waits).
5. Monitor progress via the progress bar and log list at the bottom of the window.
6. Click **Exit** to save your current settings and close the application.

### First-Time Testing Tip

**Note: EmailWithAttachedFile is not a signed program.  You may get a warning from Windows SmartScreen or your antivirus/firewall software on first run or when connecting to `smtp.office365.com:587`.  Allow the program to run and connect to your SMTP server.**

Before sending a large batch, test with a small 2-row copy of your CSV:
- Set one row to your own email address and a second row to a known invalid address.
- Verify that the valid recipient receives the email with the attachment and that your sender mailbox receives a bounce-back for the invalid address.

### Firewall / Antivirus / SmartScreen Note

Because the executable is not signed with a commercial code-signing certificate, Windows SmartScreen or your antivirus/firewall software may prompt you on first run or when connecting to `smtp.office365.com:587`. Allow the program to run and connect to your SMTP server.

---

## Input File Format

The input file must be a comma-separated `.csv` file with a header row. It can be created by DonorStatement, Excel (saved as `.csv`), or a text editor.

Required columns:
- **`Name`** — Recipient name used to replace `<NAME>` in the email template.
- **`Email`** — Recipient email address. Multiple addresses for the same recipient can be separated by semicolons (`;`).
- **`FileName`** — Attachment file path. Relative paths are resolved relative to the directory containing the input CSV file.

Example (note that the `Email` column can contain multiple email addresses separated by semicolons `;`):
```csv
NameLastFirst,Name,FileName,Email
"Doe, John","John Doe","Doe.John.pdf","name@outlook.com"
"Jones, Tom","Tom Jones","C:\Temp\TaxReceipt\Output\Jones.Tom.pdf","name@yahoo.com; name2@ya.com"
```

---

## Example Template File and `<NAME>` Tag

The email body is read from a plain-text (`.txt`) file (use Notepad or a plain-text editor, not Microsoft Word). Any occurrence of `<NAME>` (case-insensitive) is replaced with the value from the CSV's `Name` column.

Example `template.txt`:
```text
Hi <NAME>,

Attached is your donation statement for this year.

Thank you for your support!

Jim Smith
Administrator
Street Address
Email Address
Website URL
```

---

## Output File Format

After a batch finishes (or is stopped), a results CSV is written to the same folder as the input file, named:

```text
<InputFileName>out.csv
```

For example, `donors.csv` produces `donorsout.csv`.

The output file contains all columns from the input CSV plus two additional columns:
- **`Status`**
  - `Sent` — Accepted by the SMTP server.
  - `Error` — Failed to send (check `Message` for details).
  - `NoEmailAddress` — The `Email` cell was blank.
  - `NotSent` — Skipped (for example, if the batch was stopped before reaching this row).
- **`Message`** — Error details when `Status` is not `Sent` (newlines are replaced with `;`).

> **Note:** If an email address is syntactically valid but does not exist on the destination server, `Status` will still show `Sent` because the local SMTP server accepted it; a bounce-back notification will arrive in the `From Email Addr` inbox later.

---

## Configuration File

User settings (excluding tokens, which are stored separately in the DPAPI-encrypted MSAL cache) are automatically saved on exit to:

```text
%AppData%\EmailWithAttachedFile\ConfigurationEmailWithAttachment.xml
```

Default SMTP settings stored in this file (editable in XML if you use a different server/port):
- **`SmtpServer`:** `smtp.office365.com`
- **`SmtpPort`:** `587` (uses `STARTTLS`)
- **`SmtpScopes`:** `https://outlook.office.com/SMTP.Send`, `offline_access`

---

## SMTP Log File

SMTP protocol traffic is logged to:

```text
%TEMP%\EmailWithAttachedFileSmtp.log
```

- **Startup rotation:** On application startup, if `EmailWithAttachedFileSmtp.log` is larger than **1 MB** (`1,048,576` bytes), any existing `EmailWithAttachedFileSmtp.bak` is deleted, the `.log` file is renamed to `.bak`, and a new `.log` file is created on the next connection.
- **Privacy & size:** Authentication secrets are redacted (`RedactSecrets = true`), and SMTP `DATA` payloads (email bodies and base64 attachments) are omitted (`<message body and attachments omitted>`), keeping only SMTP commands and server responses.
