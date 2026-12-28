# Setting Up Application ID for Microsoft 365 Email Sending
This is desgined to only need to request email credentials once.  Someone with admin credentials will be needed to setup permissions in the Microsfoft Encarta website.  Information
follows the program.

This program uses several nuget packages:

* Microsoft.Identity.Client: This is the official Microsoft Authentication Library (MSAL). It launches that single login window at startup and securely downloads your OAuth2 access token.
* MailKit: This handles the background connection to https://office365.com and executes the bulk sending process.
* MimeKit: This is a sub-dependency of MailKit that compiles your files, text, and CC addresses into a properly formatted internet email message.

To install the required libraries for this project, you can use the .NET CLI (Command Line Interface).
Open your terminal or command prompt, navigate to your project's root folder (where your .csproj file is located), and execute these three commands one by one:

```shell
dotnet add package Microsoft.Identity.Client
dotnet add package MailKit
dotnet add package MimeKit
```
## Test Program


```cpp
using System;
using System.IO;
using System.Collections.Generic;
using System.Threading.Tasks;
using Microsoft.Identity.Client;
using MailKit.Net.Smtp;
using MailKit.Security;
using MimeKit;

class Program
{
    static async Task Main(string[] args)
    {
        // 1. CONFIGURATION - Paste your Admin IDs here
        string tenantId = "YOUR_ORGANIZATION_TENANT_ID"; 
        string clientId = "YOUR_AZURE_APP_REGISTRATION_CLIENT_ID"; 
        string senderEmail = "your.email@yourwork.com";
        
        string csvFilePath = @"C:\YourLettersFolder\letters_list.csv";
        string lettersFolderPath = @"C:\YourLettersFolder\";

        // 2. FETCH THE TOKEN (Triggers exactly ONE login prompt at startup)
        var scopes = new[] { "https://office.com" };
        var pca = PublicClientApplicationBuilder.Create(clientId)
            .WithAuthority(AzureCloudInstance.Worldwide, tenantId)
            .WithRedirectUri("http://localhost")
            .Build();

        Console.WriteLine("Please sign into your admin/work account via the pop-up window...");
        var authResult = await pca.AcquireTokenInteractive(scopes).ExecuteAsync();
        string accessToken = authResult.AccessToken;
        Console.WriteLine("Login successful! Parsing CSV and starting mail merge...");

        // 3. PARSE THE CSV FILE
        List<CsvRow> csvRecords;
        try
        {
            csvRecords = ParseLettersCsv(csvFilePath);
            Console.WriteLine($"Successfully loaded {csvRecords.Count} records from CSV.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reading CSV file: {ex.Message}");
            return;
        }

        // 4. REUSE THE SAME TOKEN TO LOOP THROUGH RECORDS
        using (var client = new SmtpClient())
        {
            await client.ConnectAsync("://office365.com", 587, SecureSocketOptions.StartTls);

            // Authenticate once using our single-sign-on OAuth2 token
            var oauth2 = new SaslMechanismOAuth2(senderEmail, accessToken);
            await client.AuthenticateAsync(oauth2);

            foreach (var row in csvRecords)
            {
                try
                {
                    var message = new MimeMessage();
                    message.From.Add(new MailboxAddress("Your Name Or Company", senderEmail));
                    
                    // Add Primary Email (To)
                    message.To.Add(new MailboxAddress("", row.Email1));
                    
                    // Add Secondary Email (CC) if it exists in the CSV row
                    if (!string.IsNullOrEmpty(row.Email2))
                    {
                        message.Cc.Add(new MailboxAddress("", row.Email2));
                    }

                    message.Subject = "Your Personalized Letter";

                    // Build email content and attach the file dynamically
                    var bodyBuilder = new BodyBuilder { TextBody = "Please find your attached letter enclosed." };
                    string fullFilePath = Path.Combine(lettersFolderPath, row.Filename);

                    if (!File.Exists(fullFilePath))
                    {
                        Console.WriteLine($"[WARNING] File missing, skipping row: {row.Filename}");
                        continue;
                    }

                    bodyBuilder.Attachments.Add(fullFilePath);
                    message.Body = bodyBuilder.ToMessageBody();

                    // Sends instantly and silently in the background
                    await client.SendAsync(message);
                    Console.WriteLine($"[SENT] {row.Filename} sent to {row.Email1} {(string.IsNullOrEmpty(row.Email2) ? "" : "and " + row.Email2)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[ERROR] Failed to send {row.Filename}: {ex.Message}");
                }
            }

            await client.DisconnectAsync(true);
        }

        Console.WriteLine("\nAll emails processed successfully without re-prompting!");
    }

    // Custom CSV Parsing Logic
    private static List<CsvRow> ParseLettersCsv(string path)
    {
        var records = new List<CsvRow>();

        if (!File.Exists(path))
            throw new FileNotFoundException("The specified CSV file was not found.", path);

        using (var reader = new StreamReader(path))
        {
            string headerLine = reader.ReadLine();
            if (headerLine == null) return records; // Empty file

            while (!reader.EndOfStream)
            {
                string line = reader.ReadLine();
                if (string.IsNullOrWhiteSpace(line)) continue; // Skip empty rows

                // Split by comma (handles standard CSV formats)
                string[] columns = line.Split(',');

                if (columns.Length >= 2) // Must have at least a Filename and Email1
                {
                    var row = new CsvRow
                    {
                        Filename = columns[0].Trim(),
                        Email1 = columns[1].Trim(),
                        // Check if a third column exists for Email2, otherwise leave empty
                        Email2 = columns.Length >= 3 ? columns[2].Trim() : string.Empty
                    };

                    records.Add(row);
                }
            }
        }
        return records;
    }
}

// Data mapping structure
class CsvRow
{
    public string Filename { get; set; } = string.Empty;
    public string Email1 { get; set; } = string.Empty;
    public string Email2 { get; set; } = string.Empty;
}


```
## How to get necessary ID's and permissions

You see in the program a ClientId and TenantID.  They are unique, 36-character tracking codes (GUIDs) generated by Microsoft. They act as identity credentials for your custom C# code, proving to Microsoft 365 that your program has permission to send emails from your company's network
* Tenant ID (Directory ID): This is the unique identifier for your entire organization’s Microsoft 365 network. It ensures your application is routing authentication requests directly to your specific company domain rather than someone else's company.
* Client ID (Application ID): This is a unique identifier for your specific C# script or application. It acts like a username for your program so Microsoft knows which exact app is asking to send emails.


------------------------------
## How to Find or Create Them
Because you are on a work account, you must pull these values from the cloud portal. By default, most companies allow standard employees to create their own developer keys.
## Step 1: Log In and Find Your Tenant ID

   1. Go to the [Microsoft Entra admin center](https://entra.microsoft.com/) (formerly Azure AD) and log in with your normal work email.
   2. Look at the Overview landing page.
   3. Locate Directory (tenant) ID and click the copy icon.

## Step 2: Create a Client ID for Your Code

   1. On the left sidebar menu, click Applications > App registrations.
   2. Click + New registration at the top.
   3. Give it a name (e.g., MyMailMergeTool).
   4. Set the Supported account types to Accounts in this organizational directory only (Single tenant).
   5. Under Redirect URI, select Public client/native (mobile & desktop) from the dropdown box, and type in http://localhost.
   6. Click Register.

As soon as the registration completes, you will be taken to an Overview dashboard. You will see the Application (client) ID right at the top—copy it and paste it straight into your C# script!  
## Step 3: Add Email Access
Before closing the tab, you must give this new ID permission to send mail:
   1. Click API Permissions on the left menu.
   2. Click + Add a permission > select Microsoft Graph.
   3. Choose Delegated permissions.
   4. Search for SMTP.Send or Mail.Send, check the box, and click Add permissions. 

(Note: If your company has strict security rules, a window might appear saying "Requires Admin Consent." If this happens, you will just need to email your Client ID to your internal corporate IT Helpdesk so they can approve your script).
If you'd like, let me know:

* 
* Do you have access to the Entra portal, or do you need to ask your IT team for these IDs?
* 

## The Direct Admin URL
To go directly to the administrative app registration blade, use this link:
 https://entra.microsoft.com/
------------------------------
## How to Navigate There as an Admin
If you prefer to click through the portal manually, follow these steps:

   1. Open the [Microsoft Entra Admin Center](https://entra.microsoft.com/).
   2. Look at the left sidebar and expand the Identity menu [1].
   3. Click on Applications to expand the sub-menu [1].
   4. Click on App registrations (it sits right above Enterprise applications) [1].

If you still don't see it, you may be in a scoped view. Click the All services search bar at the very top center of the portal, type "App registrations", and click it from the search results to go straight there.
------------------------------
## Step-by-Step Configuration for Your Code
Once you click + New registration, configure it exactly like this to match your C# code:

   1. Name: Local Mail Merge Utility
   2. Supported account types: Select Accounts in this organizational directory only (Your Org Only - Single Tenant).
   3. Redirect URI:
   * Change the dropdown from Web to Public client/native (mobile & desktop).
      * Type http://localhost into the box.
   4. Click Register.

## Final Touch: Granting the SMTP Permission
As soon as the page reloads, you will see your Application (client) ID and Directory (tenant) ID right on the main screen [1]. Copy those for your script, then do this to finalize permissions:

   1. Click API permissions on the left menu of the new app registration.
   2. Click + Add a permission > Microsoft Graph.
   3. Select Delegated permissions.
   4. Search for SMTP.Send, check the box, and click Add permissions.
   5. Crucial Admin Step: Click the "Grant admin consent for [Your Company Name]" button right next to the add button. This will force a green checkmark to appear, ensuring your C# program will never prompt you or your users for permission during execution.

Once you have grabbed your Client ID and Tenant ID, let me know if you need me to write the C# CSV text parsing method to tie the data directly into your loop!


#### App Registrations:
https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade/quickStartType~/null/sourceType/Microsoft_AAD_IAM


### EmailWithAttachedFiles

https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationMenuBlade/~/Overview/quickStartType~/null/sourceType/Microsoft_AAD_IAM/appId/6a899a9b-f015-4cef-9be5-091989875bcf/objectId/48a3c875-a689-492e-a581-016fe8d45997/isMSAApp~/false/defaultBlade/Overview/appSignInAudience/AzureADMyOrg/servicePrincipalCreated~/true
