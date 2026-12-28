using System.Diagnostics;

internal static class DiagnosticMeasurements
{
    public static double Median(List<double> samples)
    {
        samples.Sort();
        return (samples[(samples.Count - 1) / 2] + samples[samples.Count / 2]) / 2;
    }

    public static void WritePeakRss(string suite)
    {
        using var process = Process.GetCurrentProcess();
        long bytes = process.PeakWorkingSet64;
        Console.WriteLine(FormattableString.Invariant(
            $"  {suite} benchmark process peak RSS = {bytes / 1048576.0:F2} MiB ({bytes} bytes, process lifetime through this suite; includes setup and warmup, excludes child processes and database servers)"));
    }
}
