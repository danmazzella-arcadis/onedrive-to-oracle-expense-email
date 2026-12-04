namespace ExpenseReceiptSender;

public sealed class AutomationLogger
{
    private readonly string logFile;

    public AutomationLogger(string logFile)
    {
        this.logFile = logFile;
        Directory.CreateDirectory(Path.GetDirectoryName(logFile)!);
    }

    public void Info(string message) => Write("INFO", message);

    public void Warn(string message) => Write("WARN", message);

    public void Error(string message) => Write("ERROR", message);

    private void Write(string level, string message)
    {
        var line = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss}  {level,-5} {message}";
        File.AppendAllText(logFile, line + Environment.NewLine);
    }
}

public static class ExpenseFileOperations
{
    public static string GetUniqueDestination(string directory, string fileName)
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

    public static void MoveAfterSuccessfulSend(string sourceFile, string sentDirectory)
    {
        var destination = GetUniqueDestination(sentDirectory, Path.GetFileName(sourceFile));
        File.Move(sourceFile, destination, overwrite: false);
    }
}
