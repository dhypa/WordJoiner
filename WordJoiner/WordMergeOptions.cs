namespace WordJoiner;

public sealed record WordMergeOptions(
    IReadOnlyList<string> InputFiles,
    string OutputFile,
    bool InsertPageBreakBetweenDocuments);
