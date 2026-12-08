# Expense Receipt Sender

Expense Receipt Sender is a Windows desktop application that monitors a local OneDrive folder and sends newly added expense files through Microsoft Outlook to Oracle expense processing.

## What It Does

- Watches the configured incoming folder automatically.
- Sends files as Outlook email attachments.
- Moves a file only after a successful send.
- Uses unique numbered filenames for collisions.
- Records activity in the application and a log file.
- Runs from the Windows system tray and can start minimized.

## Requirements

### Windows

- Windows 10 or Windows 11, 64-bit.
- Microsoft Outlook desktop installed and signed in.
- An Outlook account with the sender address you intend to use.
- Microsoft OneDrive installed and synchronized.
- Permission to create folders and files under the current Windows user profile.

The app uses Outlook COM automation, so Outlook must be running or able to start in the same Windows session.

### Software

1. **.NET 8 SDK** — repository SDK `8.0.428` is pinned in `global.json`.
2. **Visual Studio Code**.
3. **Git** — optional unless cloning or updating from source control.
4. **Microsoft 365/Office Outlook desktop** — browser-only Outlook is not sufficient.

### Recommended VS Code Extensions

- **C# Dev Kit** by Microsoft.
- **.NET Install Tool** by Microsoft.

C# Dev Kit provides project discovery, IntelliSense, debugging, and test integration.

## Verify Prerequisites

Open PowerShell and run:

```powershell
dotnet --info
dotnet --version
git --version
```

`dotnet --version` should report a compatible .NET 8 SDK. Reload VS Code from `Ctrl+Shift+P` with **Developer: Reload Window** if C# language support does not appear after installing C# Dev Kit.

## Get the Source

Open an existing checkout:

```powershell
cd C:\path\to\onedeive-to-oracle
code .
```

Or clone the repository:

```powershell
git clone <repository-url>
cd onedeive-to-oracle
code .
```

The application project is in `ExpenseReceiptSender/`. Tests are in `ExpenseReceiptSender.Tests/`.

## Restore and Build

Restore dependencies and build Debug:

```powershell
dotnet restore ExpenseReceiptSender\ExpenseReceiptSender.csproj
dotnet build ExpenseReceiptSender\ExpenseReceiptSender.csproj -c Debug
```

The Debug executable is written to:

```text
ExpenseReceiptSender\bin\Debug\net8.0-windows\ExpenseReceiptSender.exe
```

Build Release:

```powershell
dotnet build ExpenseReceiptSender\ExpenseReceiptSender.csproj -c Release
```

The Release executable is written to:

```text
ExpenseReceiptSender\bin\Release\net8.0-windows\ExpenseReceiptSender.exe
```

## Run the Application

Run from the repository root:

```powershell
dotnet run --project ExpenseReceiptSender\ExpenseReceiptSender.csproj
```

Or launch the Debug executable:

```powershell
Start-Process .\ExpenseReceiptSender\bin\Debug\net8.0-windows\ExpenseReceiptSender.exe
```

When rebuilding, stop the running application first because Windows may lock the executable:

```powershell
Get-Process ExpenseReceiptSender -ErrorAction SilentlyContinue | Stop-Process -Force
dotnet build ExpenseReceiptSender\ExpenseReceiptSender.csproj -c Debug
```

## Configure the Application

On first startup, defaults are derived from the logged-in Windows user:

- Incoming folder: `<OneDrive>\expenses`
- Sent folder: `<OneDrive>\expenses\sent`
- Log file: `<OneDrive>\expenses\sent\expense-send.log`
- Sender address: `UPN` environment variable when available

Configure these fields in the application:

- **Source folder** — watched for files to send.
- **Sent folder** — destination for successfully sent files.
- **Log file** — text log location.
- **Sender** — exact SMTP address configured in Outlook.
- **Recipient** — Oracle expense receipt email address.
- **Scan interval** — number of minutes between automatic scans; default is 60.
- **Monitor folder automatically** — enables or pauses automatic scanning.
- **Start minimized to system tray** — opens directly into the tray.

Use the folder icon beside Source folder, Sent folder, and Log file to open that location in Windows Explorer.

Settings are stored at:

```text
%APPDATA%\ExpenseReceiptSender\settings.json
```

Selecting **Save Settings** immediately:

- Saves all fields.
- Reschedules the timer.
- Resumes or stops monitoring as configured.
- Runs an immediate scan when monitoring is enabled.

Closing the window keeps the monitor running in the system tray. Use the tray menu to restore or exit.

## Instant Receipt Flow

- The application watches the source folder and starts a send shortly after a receipt appears, instead of waiting for the next timed scan.
- It briefly waits for OneDrive downloads to settle, preventing partially copied files from being sent.
- Receipt files can be dragged directly onto the application window; they are copied to the configured source folder and sent automatically when monitoring is enabled.
- The queue and recent activity remain visible while the app runs in the system tray.

## Run Tests

Run the test project:

```powershell
dotnet run --project ExpenseReceiptSender.Tests\ExpenseReceiptSender.Tests.csproj
```

Tests cover file moves, filename collisions, and log levels.

## Typical VS Code Workflow

1. Open the repository with `code .`.
2. Wait for C# project discovery.
3. Open `ExpenseReceiptSender/Main.cs`.
4. Press `Ctrl+Shift+B` or run the terminal build commands.
5. Start Outlook and sign in.
6. Run the application.
7. Review sender and recipient settings, then save.
8. Place a test file in the source folder.
9. Select **Send Pending Now**.
10. Verify the email, sent folder movement, and log entry.

## Publish a Standalone Build

Framework-dependent Windows x64 publish:

```powershell
dotnet publish ExpenseReceiptSender\ExpenseReceiptSender.csproj -c Release -r win-x64 --self-contained false -o publish\win-x64
```

Run it:

```powershell
Start-Process .\publish\win-x64\ExpenseReceiptSender.exe
```

A framework-dependent publish requires the .NET 8 Desktop Runtime on the target computer.

Self-contained Windows x64 publish:

```powershell
dotnet publish ExpenseReceiptSender\ExpenseReceiptSender.csproj -c Release -r win-x64 --self-contained true -o publish\win-x64-self-contained
```

## Troubleshooting

### Outlook Cannot Be Attached

- Start Outlook before starting the automation.
- Sign in to the Outlook desktop application.
- Confirm the sender address exactly matches an account in Outlook.
- Do not launch multiple automation instances.

### Outlook Does Not Send

- Confirm the sender account can send mail.
- Confirm the recipient address is valid.
- Check Outlook security prompts or COM automation restrictions.
- Search the log file for `Failed to send` or `Automation stopped`.

### Source Folder Is Not Found

- Verify OneDrive is synchronized and the folder exists locally.
- Use the Source folder field to choose a valid directory.
- Save settings after changing the folder.

### C# or SDK Is Not Recognized

- Run `dotnet --list-sdks`.
- Confirm an SDK beginning with `8.` is installed.
- Reinstall C# Dev Kit if project discovery remains unavailable.
- Close and reopen VS Code after installing the SDK.

## First-Time Safety Check

Before processing production receipts:

1. Configure a test recipient address.
2. Place one disposable test file in the source folder.
3. Select **Send Pending Now**.
4. Verify the email was sent.
5. Confirm the file moved to the sent folder.
6. Review the activity panel and log file.
7. Change to the production recipient after the test succeeds.

# Improvement prompt
Look at the application GUI and architecture first. Then innovate: think about the user experience and think outside the box. Make bold choices that improves the user experience, further automates manual work, or the look and feel that will make the end user delighted. Use any tool at your disposal or ask me to include a new tool or architecture update. You must ship a change.