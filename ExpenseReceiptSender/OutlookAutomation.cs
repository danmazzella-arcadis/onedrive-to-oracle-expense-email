using System.Diagnostics;
using System.Runtime.InteropServices;

namespace ExpenseReceiptSender;

public sealed class OutlookAutomation
{
    private readonly AppConfiguration _configuration;

    public OutlookAutomation(AppConfiguration configuration)
    {
        _configuration = configuration;
    }

    public string SendPendingFiles()
    {
        Directory.CreateDirectory(_configuration.SourceDirectory);
        Directory.CreateDirectory(_configuration.SentDirectory);

        var logger = new AutomationLogger(_configuration.LogFile);
        var messages = new List<string>();

        object? outlook = null;
        object? namespaceObject = null;

        try
        {
            var outlookType = Type.GetTypeFromProgID("Outlook.Application", throwOnError: true);
            if (outlookType is null)
            {
                throw new InvalidOperationException("Outlook COM registration was not found.");
            }

            try
            {
                outlook = GetActiveOutlookObject();
            }
            catch (COMException)
            {
                if (Process.GetProcessesByName("OUTLOOK").Length > 0)
                {
                    throw new InvalidOperationException("Outlook is running, but the automation could not attach to it.");
                }

                var outlookExe = @"C:\Program Files\Microsoft Office\root\Office16\OUTLOOK.EXE";
                if (File.Exists(outlookExe))
                {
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
                        Thread.Sleep(TimeSpan.FromSeconds(2));
                    }
                }

                if (outlook is null)
                {
                    throw new InvalidOperationException("Could not connect to Outlook. Start Outlook and allow it to finish loading.");
                }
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
                    if (string.Equals((string)account.SmtpAddress, _configuration.SenderAddress, StringComparison.OrdinalIgnoreCase))
                    {
                        senderAccount = account;
                        break;
                    }
                }
                catch (COMException)
                {
                }
            }

            if (senderAccount is null)
            {
                throw new InvalidOperationException($"Outlook account '{_configuration.SenderAddress}' is not configured.");
            }

            var subject = $"Expense sent {DateTime.Now:yyyy-MM-dd HH:mm}";
            var files = Directory.EnumerateFiles(_configuration.SourceDirectory, "*", SearchOption.TopDirectoryOnly).ToArray();
            logger.Info($"Found {files.Length} file(s) in the expense directory.");

            foreach (var file in files)
            {
                object? mail = null;
                try
                {
                    mail = outlookApp.CreateItem(0);
                    dynamic mailItem = mail;
                    mailItem.SendUsingAccount = senderAccount;
                    mailItem.To = _configuration.RecipientAddress;
                    mailItem.Subject = subject;
                    mailItem.Attachments.Add(file);
                    mailItem.Send();

                    var destination = ExpenseFileOperations.GetUniqueDestination(_configuration.SentDirectory, Path.GetFileName(file));
                    ExpenseFileOperations.MoveAfterSuccessfulSend(file, _configuration.SentDirectory);
                    var message = $"SENT and MOVED: {Path.GetFileName(file)}";
                    logger.Info($"{message} -> {destination}");
                    messages.Add(message);
                }
                catch (Exception ex)
                {
                    var message = $"Failed to send '{Path.GetFileName(file)}': {ex.Message}";
                    logger.Error(message);
                    messages.Add(message);
                }
                finally
                {
                    ReleaseCom(mail);
                }
            }

            try { mapi.Logoff(); } catch { }
            return messages.Count == 0 ? "No new files found." : string.Join(Environment.NewLine, messages);
        }
        catch (Exception ex)
        {
            logger.Error($"Automation stopped: {ex.Message}");
            return ex.Message;
        }
        finally
        {
            ReleaseCom(namespaceObject);
            ReleaseCom(outlook);
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }
    }

    private static void ReleaseCom(object? comObject)
    {
        if (comObject is not null && Marshal.IsComObject(comObject)) Marshal.ReleaseComObject(comObject);
    }

    [DllImport("ole32.dll", PreserveSig = true)]
    private static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string progId, out Guid clsid);

    [DllImport("oleaut32.dll", PreserveSig = true)]
    private static extern int GetActiveObject(ref Guid clsid, IntPtr reserved, out IntPtr punk);

    private static object GetActiveOutlookObject()
    {
        if (CLSIDFromProgID("Outlook.Application", out var clsid) != 0)
            throw new COMException("Could not resolve the Outlook.Application CLSID.");
        var result = GetActiveObject(ref clsid, IntPtr.Zero, out var unknown);
        if (result != 0 || unknown == IntPtr.Zero)
            throw new COMException("Outlook.Application is not registered as a running COM object.", result);
        return Marshal.GetObjectForIUnknown(unknown);
    }
}
