namespace Microsoft.M365Tool.Cli.Watch;

/// <summary>
/// Parses schedule strings into polling intervals.
/// Supports duration ("30s", "5m", "1h"), cron, and time-of-day formats.
/// </summary>
public static class ScheduleParser
{
    private const int MinIntervalMs = 30_000; // 30 seconds minimum

    /// <summary>Parse a schedule string and return the interval in milliseconds.</summary>
    public static ScheduleInfo Parse(string schedule)
    {
        if (string.IsNullOrWhiteSpace(schedule))
            throw new ArgumentException("Schedule cannot be empty.");

        schedule = schedule.Trim();

        // Cron not yet implemented — placeholder
        if (schedule.StartsWith("cron:", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException("Cron schedules are not yet supported in the .NET implementation.");

        // Time-of-day not yet implemented
        if (schedule.StartsWith("at:", StringComparison.OrdinalIgnoreCase))
            throw new NotSupportedException("Time-of-day schedules are not yet supported in the .NET implementation.");

        // Duration format: "30s", "5m", "1h", "2h30m"
        var ms = ParseDuration(schedule);
        if (ms < MinIntervalMs)
            throw new ArgumentException($"Schedule interval must be at least 30 seconds (got {schedule}).");

        return new ScheduleInfo(ms);
    }

    /// <summary>Parse a duration string (e.g., "30s", "5m", "2h30m") into milliseconds.</summary>
    public static int ParseDuration(string duration)
    {
        int totalMs = 0;
        int current = 0;

        foreach (char c in duration)
        {
            if (char.IsDigit(c))
            {
                current = current * 10 + (c - '0');
            }
            else
            {
                switch (char.ToLowerInvariant(c))
                {
                    case 's':
                        totalMs += current * 1000;
                        current = 0;
                        break;
                    case 'm':
                        totalMs += current * 60 * 1000;
                        current = 0;
                        break;
                    case 'h':
                        totalMs += current * 60 * 60 * 1000;
                        current = 0;
                        break;
                    default:
                        throw new ArgumentException($"Invalid duration character: '{c}' in '{duration}'.");
                }
            }
        }

        // Trailing number without unit — treat as seconds
        if (current > 0)
            totalMs += current * 1000;

        if (totalMs <= 0)
            throw new ArgumentException($"Invalid duration: '{duration}'.");

        return totalMs;
    }
}

/// <summary>Holds parsed schedule info.</summary>
public class ScheduleInfo
{
    public int IntervalMs { get; }

    public ScheduleInfo(int intervalMs)
    {
        IntervalMs = intervalMs;
    }
}
