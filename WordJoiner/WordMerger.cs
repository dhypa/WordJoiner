using System.IO;
using System.Runtime.InteropServices;

namespace WordJoiner;

public static class WordMerger
{
    // Late-bound Word constants. This avoids needing Microsoft.Office.Interop.Word / office.dll.
    private const int WdDoNotSaveChanges = 0;
    private const int WdAlertsNone = 0;
    private const int WdCollapseEnd = 0;
    private const int WdPageBreak = 7;
    private const int WdFormatDocument97 = 0;
    private const int WdFormatXmlDocument = 12;

    public static Task MergeAsync(
        WordMergeOptions options,
        IProgress<MergeProgress>? progress,
        CancellationToken cancellationToken)
    {
        return Task.Run(() => Merge(options, progress, cancellationToken), cancellationToken);
    }

    private static void Merge(
        WordMergeOptions options,
        IProgress<MergeProgress>? progress,
        CancellationToken cancellationToken)
    {
        if (options.InputFiles.Count == 0)
            throw new InvalidOperationException("No Word files were selected to merge.");

        object? wordApplication = null;
        object? outputDocument = null;

        try
        {
            wordApplication = CreateWordApplication();
            dynamic word = wordApplication;

            word.Visible = false;
            word.DisplayAlerts = WdAlertsNone;
            word.ScreenUpdating = false;

            outputDocument = word.Documents.Add();
            ClearBlankStarterParagraph(outputDocument);

            for (var index = 0; index < options.InputFiles.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();

                var file = options.InputFiles[index];

                progress?.Report(new MergeProgress(
                    index + 1,
                    options.InputFiles.Count,
                    $"Adding {Path.GetFileName(file)}"));

                InsertFileAtEnd(
                    outputDocument,
                    file,
                    addPageBreakBefore: options.InsertPageBreakBetweenDocuments && index > 0);
            }

            Directory.CreateDirectory(
                Path.GetDirectoryName(options.OutputFile) ?? Environment.CurrentDirectory);

            dynamic document = outputDocument;
            document.SaveAs2(
                FileName: options.OutputFile,
                FileFormat: GetSaveFormat(options.OutputFile));
        }
        finally
        {
            if (outputDocument is not null)
            {
                try
                {
                    dynamic document = outputDocument;
                    document.Close(SaveChanges: WdDoNotSaveChanges);
                }
                catch
                {
                    // Ignore cleanup errors.
                }
                finally
                {
                    ReleaseComObject(outputDocument);
                }
            }

            if (wordApplication is not null)
            {
                try
                {
                    dynamic word = wordApplication;
                    word.Quit(SaveChanges: WdDoNotSaveChanges);
                }
                catch
                {
                    // Ignore cleanup errors.
                }
                finally
                {
                    ReleaseComObject(wordApplication);
                }
            }
        }
    }

    private static object CreateWordApplication()
    {
        var wordType = Type.GetTypeFromProgID("Word.Application");

        if (wordType is null)
        {
            throw new InvalidOperationException(
                "Microsoft Word could not be started because it is not installed or is not registered as a COM application on this computer.");
        }

        try
        {
            return Activator.CreateInstance(wordType)
                   ?? throw new InvalidOperationException("Microsoft Word could not be started.");
        }
        catch (COMException exception)
        {
            throw new InvalidOperationException(
                "Microsoft Word could not be started. Check that the desktop version of Word is installed and working, then try again.",
                exception);
        }
    }

    private static void ClearBlankStarterParagraph(object documentObject)
    {
        object? contentRange = null;

        try
        {
            dynamic document = documentObject;
            contentRange = document.Content;
            dynamic range = contentRange;

            string text = range.Text;
            if (text == "\r" || string.IsNullOrWhiteSpace(text))
            {
                range.Delete();
            }
        }
        finally
        {
            if (contentRange is not null)
                ReleaseComObject(contentRange);
        }
    }

    private static void InsertFileAtEnd(
        object outputDocumentObject,
        string inputFile,
        bool addPageBreakBefore)
    {
        object? endRange = null;

        try
        {
            dynamic outputDocument = outputDocumentObject;
            endRange = outputDocument.Content;
            dynamic range = endRange;

            range.Collapse(Direction: WdCollapseEnd);

            if (addPageBreakBefore)
            {
                range.InsertBreak(Type: WdPageBreak);
                range.Collapse(Direction: WdCollapseEnd);
            }

            range.InsertFile(
                FileName: inputFile,
                Range: Type.Missing,
                ConfirmConversions: false,
                Link: false,
                Attachment: false);
        }
        catch (COMException exception)
        {
            throw new InvalidOperationException(
                $"Word failed while inserting '{inputFile}'. The file may be protected, corrupted, open exclusively, or require a password.",
                exception);
        }
        finally
        {
            if (endRange is not null)
                ReleaseComObject(endRange);
        }
    }

    private static int GetSaveFormat(string outputFile)
    {
        var extension = Path.GetExtension(outputFile);

        return extension.Equals(".doc", StringComparison.OrdinalIgnoreCase)
            ? WdFormatDocument97
            : WdFormatXmlDocument;
    }

    private static void ReleaseComObject(object comObject)
    {
        try
        {
            if (Marshal.IsComObject(comObject))
                Marshal.FinalReleaseComObject(comObject);
        }
        catch
        {
            // Ignore cleanup errors.
        }
    }
}