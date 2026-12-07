using System.Diagnostics;
using System.Runtime.InteropServices;
using ExpenseReceiptSender;

var userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
var oneDrive = Environment.GetEnvironmentVariable("OneDriveCommercial")
    ?? Environment.GetEnvironmentVariable("OneDrive")
    ?? Path.Combine(userProfile, "OneDrive");
var sourceDirectory = Path.Combine(oneDrive, "expenses");
var sentDirectory = Path.Combine(sourceDirectory, "sent");
var logFile = Path.Combine(sentDirectory, "expense-send.log");
var senderAddress = Environment.GetEnvironmentVariable("UPN")?.Trim() ?? string.Empty;
const string recipientAddress = "";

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
    var outlookProcessCount = Process.GetProcessesByName("OUTLOOK").Length;
    logger.Info($"Detected {outlookProcessCount} running Outlook process(es); attempting to attach to the existing session.");

    var outlookType = Type.GetTypeFromProgID("Outlook.Application", throwOnError: true);
    if (outlookType is null)
    {
        logger.Error("Outlook COM registration was not found.");
        return 1;
    }

    try
    {
        outlook = GetActiveOutlookObject();
        logger.Info("Attached to the existing Outlook COM session.");
    }
    catch (COMException ex)
    {
        logger.Warn($"Existing Outlook COM session was not available. HRESULT=0x{ex.HResult:X8}: {ex.Message}");

        if (outlookProcessCount > 0)
        {
            logger.Error("Outlook is running, but the automation could not attach. It will not create another Outlook instance.");
            return 1;
        }

        var outlookExe = @"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE";
        if (File.Exists(outlookExe))
        {
            logger.Info("Starting Outlook because no Outlook process is running.");
            Process.Start(new ProcessStartInfo(outlookExe) { Arguments = "/recycle", UseShellExecute = true });
        }

        for (var attempt = 1; attempt <= 10 && outlook is null; attempt++)
        {
            try
            {
                outlook = Activator.CreateInstance(outlookType);
            }
            catch (COMException) when (attempt < 10)
            {
                logger.Warn($"Outlook COM connection attempt {attempt} failed; retrying.");
                Thread.Sleep(TimeSpan.FromSeconds(2));
            }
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

    var files = Directory.EnumerateFiles(sourceDirectory, "*", SearchOption.TopDirectoryOnly).ToArray();
    logger.Info($"Found {files.Length} file(s) in the expense directory.");

    foreach (var file in files)
    {
        logger.Info($"Sending file: {Path.GetFileName(file)}");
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

static void ReleaseCom(object? comObject)
{
    if (comObject is not null && Marshal.IsComObject(comObject))
    {
        Marshal.ReleaseComObject(comObject);
    }
}

[DllImport("ole32.dll", PreserveSig = true)]
static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);

[DllImport("oleaut32.dll", PreserveSig = true)]
static extern int GetActiveObject(ref Guid clsid, IntPtr reserved, out IntPtr punk);

static object GetActiveOutlookObject()
{
    var clsidResult = CLSIDFromProgID("Outlook.Application", out var outlookClsid);
    if (clsidResult != 0)
    {
        throw new COMException("Could not resolve the Outlook.Application CLSID.", clsidResult);
    }

    var result = GetActiveObject(ref outlookClsid, IntPtr.Zero, out var unknown);
    if (result != 0 || unknown == IntPtr.Zero)
    {
        throw new COMException("Outlook.Application is not registered as a running COM object.", result);
    }

    return Marshal.GetObjectForIUnknown(unknown);
}

