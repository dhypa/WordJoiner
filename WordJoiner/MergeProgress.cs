namespace WordJoiner;

public sealed record MergeProgress(int CurrentFileNumber, int TotalFiles, string CurrentFileName)
{
    public int Percent => TotalFiles <= 0 ? 0 : (int)Math.Round(CurrentFileNumber * 100.0 / TotalFiles);
}
