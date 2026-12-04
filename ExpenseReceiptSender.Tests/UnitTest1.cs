using ExpenseReceiptSender;

static class UnitTest1
{
    private static void Assert(bool condition, string message)
    {
        if (!condition)
        {
            throw new InvalidOperationException(message);
        }
    }

    public static int Main()
    {
        var root = Path.Combine(Path.GetTempPath(), $"ExpenseReceiptSender.Tests-{Guid.NewGuid():N}");
        Directory.CreateDirectory(root);

        try
        {
            var sentDirectory = Path.Combine(root, "sent");
            Directory.CreateDirectory(sentDirectory);

            var original = Path.Combine(root, "receipt.pdf");
            File.WriteAllText(original, "receipt");

            ExpenseFileOperations.MoveAfterSuccessfulSend(original, sentDirectory);
            Assert(!File.Exists(original), "Source file should be moved.");
            Assert(File.Exists(Path.Combine(sentDirectory, "receipt.pdf")), "Sent file should use the original name.");

            var collisionSource = Path.Combine(root, "receipt.pdf");
            File.WriteAllText(collisionSource, "second receipt");
            ExpenseFileOperations.MoveAfterSuccessfulSend(collisionSource, sentDirectory);

            Assert(File.Exists(Path.Combine(sentDirectory, "receipt (1).pdf")), "Collision should create a numbered destination.");

            var logFile = Path.Combine(root, "expense-send.log");
            var logger = new AutomationLogger(logFile);
            logger.Info("Test info");
            logger.Warn("Test warning");
            logger.Error("Test error");

            var log = File.ReadAllText(logFile);
            Assert(log.Contains("INFO "), "Log should contain INFO level.");
            Assert(log.Contains("WARN "), "Log should contain WARN level.");
            Assert(log.Contains("ERROR"), "Log should contain ERROR level.");

            Console.WriteLine("3 unit tests passed.");
            return 0;
        }
        finally
        {
            Directory.Delete(root, recursive: true);
        }
    }
}