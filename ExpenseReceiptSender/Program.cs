using System.Diagnostics;
using System.Runtime.InteropServices;
using ExpenseReceiptSender;

const string sourceDirectory = @"C:\Users\DMazzella\OneDrive - ARCADIS\expenses";
const string sentDirectory = @"C:\Users\DMazzella\OneDrive - ARCADIS\expenses\sent";
const string logFile = @"C:\Users\DMazzella\OneDrive - ARCADIS\expenses\sent\expense-send.log";
const string senderAddress = "dan.mazzella@arcadis.com";
const string recipientAddress = "expense.receipt@arcadis.com";

Directory.CreateDirectory(sourceDirectory);
Directory.CreateDirectory(sentDirectory);

var logger = new AutomationLogger(logFile);
logger.Info("Expense receipt automation started.");

using var automationMutex = new Mutex(false, "Local\\ARCADIS-Expense-Receipt-Automation");
if (!automationMutex.WaitOne(0))
{
    return 0;
}

object? outlook = null;
object? namespaceObject = null;

try
{
    if (!Process.GetProcessesByName("OUTLOOK").Any())
    {
        var outlookExe = @"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE";
        if (File.Exists(outlookExe))
        {
            Process.Start(new ProcessStartInfo(outlookExe) { Arguments = "/recycle", UseShellExecute = true });
        }
    }

    var outlookType = Type.GetTypeFromProgID("Outlook.Application", throwOnError: true);
    if (outlookType is null)
    {
        logger.Error("Outlook COM registration was not found.");
        return 1;
    }

    for (var attempt = 1; attempt <= 10 && outlook is null; attempt++)
    {
        try
        {
            outlook = Activator.CreateInstance(outlookType);
        }
        catch (COMException) when (attempt < 10)
        {
            Thread.Sleep(TimeSpan.FromSeconds(2));
        }
    }

    if (outlook is null)
    {
        logger.Error("Could not connect to Outlook. Start Outlook and allow it to finish loading.");
        return 1;
    }

    dynamic outlookApp = outlook;
    namespaceObject = outlookApp.GetNamespace("MAPI");
    dynamic mapi = namespaceObject;
    mapi.Logon(null, null, false, true);

    object? senderAccount = null;
    foreach (dynamic account in mapi.Accounts)
    {
        try
        {
            string smtpAddress = account.SmtpAddress;
            if (string.Equals(smtpAddress, senderAddress, StringComparison.OrdinalIgnoreCase))
            {
                senderAccount = account;
                break;
            }
        }
        catch (COMException)
        {
            // Ignore malformed or unavailable accounts.
        }
    }

    if (senderAccount is null)
    {
        logger.Error($"Outlook account '{senderAddress}' is not configured. No files were moved.");
        return 2;
    }

    var subject = $"Expense sent {DateTime.Now:yyyy-MM-dd HH:mm}";

    foreach (var file in Directory.EnumerateFiles(sourceDirectory, "*", SearchOption.TopDirectoryOnly))
    {
        object? mail = null;
        try
        {
            mail = outlookApp.CreateItem(0);
            dynamic mailItem = mail;
            mailItem.SendUsingAccount = senderAccount;
            mailItem.To = recipientAddress;
            mailItem.Subject = subject;
            mailItem.Attachments.Add(file);
            mailItem.Send();

            var destination = ExpenseFileOperations.GetUniqueDestination(sentDirectory, Path.GetFileName(file));
            ExpenseFileOperations.MoveAfterSuccessfulSend(file, sentDirectory);
            var destination = ExpenseFileOperations.GetUniqueDestination(sentDirectory, Path.GetFileName(file));
            logger.Info($"SENT and MOVED: {Path.GetFileName(file)} -> {destination}");
        }
        catch (Exception ex)
        {
            logger.Error($"Failed to send '{Path.GetFileName(file)}': {ex.Message}");
        }
        finally
        {
            ReleaseCom(mail);
        }
    }

    try
    {
        mapi.Logoff();
    }
    catch
    {
        // Logoff is best-effort.
    }

    return 0;
}
catch (Exception ex)
{
    logger.Error($"Automation stopped: {ex.Message}");
    return 1;
}
finally
{
    ReleaseCom(namespaceObject);
    ReleaseCom(outlook);
    GC.Collect();
    GC.WaitForPendingFinalizers();
}

static string GetUniqueDestination(string directory, string fileName)
{
    var destination = Path.Combine(directory, fileName);
    if (!File.Exists(destination))
    {
        return destination;
    }

    var baseName = Path.GetFileNameWithoutExtension(fileName);
    var extension = Path.GetExtension(fileName);
    for (var counter = 1; ; counter++)
    {
        destination = Path.Combine(directory, $"{baseName} ({counter}){extension}");
        if (!File.Exists(destination))
        {
            return destination;
        }
    }
}

static void ReleaseCom(object? comObject)
{
    if (comObject is not null && Marshal.IsComObject(comObject))
    {
        Marshal.ReleaseComObject(comObject);
    }
}

