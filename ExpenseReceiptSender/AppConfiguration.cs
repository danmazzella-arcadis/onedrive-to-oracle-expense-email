using System.Text.Json;

namespace ExpenseReceiptSender;

public sealed class AppConfiguration
{
    public string SourceDirectory { get; set; } = @"C:\Users\DMazzella\OneDrive - ARCADIS\expenses";
    public string SentDirectory { get; set; } = @"C:\Users\DMazzella\OneDrive - ARCADIS\expenses\sent";
    public string LogFile { get; set; } = @"C:\Users\DMazzella\OneDrive - ARCADIS\expenses\sent\expense-send.log";
    public string SenderAddress { get; set; } = "dan.mazzella@arcadis.com";
    public string RecipientAddress { get; set; } = "expense.receipt@arcadis.com";
    public int ScanIntervalSeconds { get; set; } = 3600;
    public bool StartMinimized { get; set; } = false;
    public bool AutoMonitor { get; set; } = true;

    private static string ConfigurationFile
    {
        get
        {
            var directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "ExpenseReceiptSender");
            Directory.CreateDirectory(directory);
            return Path.Combine(directory, "settings.json");
        }
    }

    public static AppConfiguration Load()
    {
        try
        {
            if (File.Exists(ConfigurationFile))
            {
                var json = File.ReadAllText(ConfigurationFile);
                return JsonSerializer.Deserialize<AppConfiguration>(json) ?? new AppConfiguration();
            }
        }
        catch
        {
            // A damaged settings file should not prevent the app from opening.
        }

        return new AppConfiguration();
    }

    public void Save()
    {
        var json = JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true });
        File.WriteAllText(ConfigurationFile, json);
    }
}
