using System.Text.Json;

namespace ExpenseReceiptSender;

public sealed class AppConfiguration
{
    public AppConfiguration()
    {
        var oneDrive = GetDefaultOneDriveDirectory();
        var expenses = Path.Combine(oneDrive, "expenses");

        SourceDirectory = expenses;
        SentDirectory = Path.Combine(expenses, "sent");
        LogFile = Path.Combine(expenses, "sent", "expense-send.log");
        SenderAddress = GetDefaultSenderAddress();
    }

    public string SourceDirectory { get; set; }
    public string SentDirectory { get; set; }
    public string LogFile { get; set; }
    public string SenderAddress { get; set; }
    public string RecipientAddress { get; set; } = string.Empty;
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
                var configuration = JsonSerializer.Deserialize<AppConfiguration>(json);
                if (configuration is not null)
                {
                    ApplyRuntimeDefaultsForLegacyValues(configuration);
                    return configuration;
                }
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

    private static string GetDefaultOneDriveDirectory()
    {
        var candidates = new[]
        {
            Environment.GetEnvironmentVariable("OneDriveCommercial"),
            Environment.GetEnvironmentVariable("OneDrive"),
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "OneDrive")
        };

        var existingDirectory = candidates.FirstOrDefault(
            path => !string.IsNullOrWhiteSpace(path) && Directory.Exists(path));

        if (!string.IsNullOrWhiteSpace(existingDirectory)) return existingDirectory;

        var userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        return Path.Combine(userProfile, "OneDrive");
    }

    private static string GetDefaultSenderAddress()
    {
        var userPrincipalName = Environment.GetEnvironmentVariable("UPN")?.Trim();
        return string.IsNullOrWhiteSpace(userPrincipalName) ? string.Empty : userPrincipalName;
    }

    private static void ApplyRuntimeDefaultsForLegacyValues(AppConfiguration configuration)
    {
        var defaults = new AppConfiguration();
        var userProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);

        if (IsOutsideCurrentUserProfile(configuration.SourceDirectory, userProfile)
            || string.IsNullOrWhiteSpace(configuration.SourceDirectory))
        {
            configuration.SourceDirectory = defaults.SourceDirectory;
        }

        if (IsOutsideCurrentUserProfile(configuration.SentDirectory, userProfile)
            || string.IsNullOrWhiteSpace(configuration.SentDirectory))
        {
            configuration.SentDirectory = defaults.SentDirectory;
        }

        if (IsOutsideCurrentUserProfile(configuration.LogFile, userProfile)
            || string.IsNullOrWhiteSpace(configuration.LogFile))
        {
            configuration.LogFile = defaults.LogFile;
        }

        if (!string.IsNullOrWhiteSpace(defaults.SenderAddress)
            && !string.Equals(configuration.SenderAddress, defaults.SenderAddress, StringComparison.OrdinalIgnoreCase))
        {
            configuration.SenderAddress = defaults.SenderAddress;
        }
    }

    private static bool IsOutsideCurrentUserProfile(string? path, string userProfile)
    {
        if (string.IsNullOrWhiteSpace(path) || string.IsNullOrWhiteSpace(userProfile)) return true;

        var fullPath = Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar);
        var profilePath = Path.GetFullPath(userProfile).TrimEnd(Path.DirectorySeparatorChar);
        return !fullPath.StartsWith(profilePath + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
            && !string.Equals(fullPath, profilePath, StringComparison.OrdinalIgnoreCase);
    }
}
