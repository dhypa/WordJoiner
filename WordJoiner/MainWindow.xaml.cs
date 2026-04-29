using Microsoft.Win32;
using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using WinForms = System.Windows.Forms;

namespace WordJoiner;

public partial class MainWindow : Window
{
    private static readonly HashSet<string> SupportedExtensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".docx",
        ".doc",
        ".docm",
        ".rtf"
    };

    private readonly ObservableCollection<WordFileItem> _files = new();
    private CancellationTokenSource? _mergeCancellation;
    private System.Windows.Point _dragStartPoint;
    private WordFileItem? _draggedItem;
    private string? _lastOutputFile;

    public MainWindow()
    {
        InitializeComponent();
        Files = _files;
        DataContext = this;
    }

    public ObservableCollection<WordFileItem> Files { get; }

    private void BrowseFolderButton_Click(object sender, RoutedEventArgs e)
    {
        using var dialog = new WinForms.FolderBrowserDialog
        {
            Description = "Choose the folder containing the Word files to merge",
            UseDescriptionForTitle = true,
            ShowNewFolderButton = false
        };

        if (Directory.Exists(FolderPathTextBox.Text))
        {
            dialog.SelectedPath = FolderPathTextBox.Text;
        }

        if (dialog.ShowDialog() == WinForms.DialogResult.OK)
        {
            FolderPathTextBox.Text = dialog.SelectedPath;
            SetDefaultOutputPathIfEmpty(dialog.SelectedPath);
        }
    }

    private void BrowseOutputButton_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new Microsoft.Win32.SaveFileDialog
        {
            Title = "Choose merged Word document output",
            Filter = "Word document (*.docx)|*.docx|Legacy Word document (*.doc)|*.doc",
            DefaultExt = ".docx",
            AddExtension = true,
            OverwritePrompt = true,
            FileName = GetSuggestedOutputFileName()
        };

        var currentOutput = OutputPathTextBox.Text.Trim();
        if (!string.IsNullOrWhiteSpace(currentOutput))
        {
            var currentFolder = Path.GetDirectoryName(currentOutput);
            if (Directory.Exists(currentFolder))
            {
                dialog.InitialDirectory = currentFolder;
                dialog.FileName = Path.GetFileName(currentOutput);
            }
        }
        else if (Directory.Exists(FolderPathTextBox.Text.Trim()))
        {
            dialog.InitialDirectory = FolderPathTextBox.Text.Trim();
        }

        if (dialog.ShowDialog(this) == true)
        {
            OutputPathTextBox.Text = dialog.FileName;
        }
    }

    private void ScanButton_Click(object sender, RoutedEventArgs e)
    {
        var folder = FolderPathTextBox.Text.Trim();
        if (!Directory.Exists(folder))
        {
            System.Windows.MessageBox.Show(this, "Choose a valid source folder first.", "Folder not found", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }

        var recursive = RecursiveRadioButton.IsChecked == true;
        var files = EnumerateWordFilesSafely(folder, recursive)
            .OrderBy(path => path, StringComparer.OrdinalIgnoreCase)
            .ToList();

        _files.Clear();
        for (var index = 0; index < files.Count; index++)
        {
            _files.Add(new WordFileItem(files[index], index + 1));
        }

        SetDefaultOutputPathIfEmpty(folder);
        UpdateFileCount();
        MergeProgressBar.Value = 0;
        StatusTextBlock.Text = files.Count == 0
            ? "No supported Word files were found in the selected folder."
            : $"Found {files.Count} Word file{(files.Count == 1 ? string.Empty : "s")}. Adjust the merge order, then merge.";
    }

    private async void MergeButton_Click(object sender, RoutedEventArgs e)
    {
        var outputFile = OutputPathTextBox.Text.Trim();
        if (!ValidateMergeRequest(outputFile))
        {
            return;
        }

        var inputFiles = _files.Select(file => file.FullPath).ToList();
        var options = new WordMergeOptions(
            inputFiles,
            outputFile,
            PageBreakCheckBox.IsChecked == true);

        _mergeCancellation = new CancellationTokenSource();

        SetBusyState(isBusy: true);
        MergeProgressBar.Value = 0;
        StatusTextBlock.Text = "Starting Word and preparing to merge...";

        var progress = new Progress<MergeProgress>(report =>
        {
            MergeProgressBar.Value = report.Percent;
            StatusTextBlock.Text = $"Merging {report.CurrentFileNumber}/{report.TotalFiles}: {report.CurrentFileName}";
        });

        try
        {
            await WordMerger.MergeAsync(options, progress, _mergeCancellation.Token);

            _lastOutputFile = outputFile;
            MergeProgressBar.Value = 100;
            StatusTextBlock.Text = $"Merged {_files.Count} file{(_files.Count == 1 ? string.Empty : "s")} into: {outputFile}";
            OpenOutputFileButton.IsEnabled = true;
            OpenOutputFolderButton.IsEnabled = true;

            if (OpenWhenDoneCheckBox.IsChecked == true)
            {
                OpenFile(outputFile);
            }
        }
        catch (OperationCanceledException)
        {
            StatusTextBlock.Text = "Merge cancelled. No completed output was saved by this run.";
            MergeProgressBar.Value = 0;
        }
        catch (Exception exception)
        {
            StatusTextBlock.Text = "Merge failed.";
            System.Windows.MessageBox.Show(this, exception.Message, "Merge failed", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            _mergeCancellation.Dispose();
            _mergeCancellation = null;
            SetBusyState(isBusy: false);
        }
    }

    private void CancelButton_Click(object sender, RoutedEventArgs e)
    {
        _mergeCancellation?.Cancel();
        StatusTextBlock.Text = "Cancelling after the current Word operation finishes...";
    }

    private void MoveUpButton_Click(object sender, RoutedEventArgs e)
        => MoveSelection(-1);

    private void MoveDownButton_Click(object sender, RoutedEventArgs e)
        => MoveSelection(1);

    private void MoveTopButton_Click(object sender, RoutedEventArgs e)
    {
        var selected = GetSelectedItemsInCurrentOrder();
        if (selected.Count == 0) return;

        foreach (var item in selected)
            _files.Remove(item);

        for (var index = 0; index < selected.Count; index++)
            _files.Insert(index, selected[index]);

        ReindexFiles();
        SelectItems(selected);
    }

    private void MoveBottomButton_Click(object sender, RoutedEventArgs e)
    {
        var selected = GetSelectedItemsInCurrentOrder();
        if (selected.Count == 0) return;

        foreach (var item in selected)
            _files.Remove(item);

        foreach (var item in selected)
            _files.Add(item);

        ReindexFiles();
        SelectItems(selected);
    }

    private void SortAzButton_Click(object sender, RoutedEventArgs e)
    {
        ReplaceFiles(_files.OrderBy(file => file.Name, StringComparer.OrdinalIgnoreCase)
            .ThenBy(file => file.FullPath, StringComparer.OrdinalIgnoreCase));
    }

    private void SortZaButton_Click(object sender, RoutedEventArgs e)
    {
        ReplaceFiles(_files.OrderByDescending(file => file.Name, StringComparer.OrdinalIgnoreCase)
            .ThenByDescending(file => file.FullPath, StringComparer.OrdinalIgnoreCase));
    }

    private void RemoveSelectedButton_Click(object sender, RoutedEventArgs e)
    {
        var selected = GetSelectedItemsInCurrentOrder();
        foreach (var item in selected)
        {
            _files.Remove(item);
        }

        ReindexFiles();
        UpdateFileCount();
        StatusTextBlock.Text = selected.Count == 0
            ? StatusTextBlock.Text
            : $"Removed {selected.Count} file{(selected.Count == 1 ? string.Empty : "s")} from the merge list.";
    }

    private void ClearListButton_Click(object sender, RoutedEventArgs e)
    {
        _files.Clear();
        UpdateFileCount();
        MergeProgressBar.Value = 0;
        StatusTextBlock.Text = "The merge list is empty. Scan a folder to add Word files.";
    }

    private void OpenOutputFileButton_Click(object sender, RoutedEventArgs e)
    {
        if (!string.IsNullOrWhiteSpace(_lastOutputFile) && File.Exists(_lastOutputFile))
        {
            OpenFile(_lastOutputFile);
        }
    }

    private void OpenOutputFolderButton_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_lastOutputFile)) return;

        var folder = Path.GetDirectoryName(_lastOutputFile);
        if (Directory.Exists(folder))
        {
            OpenFile(folder);
        }
    }

    private void FileGrid_PreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        _dragStartPoint = e.GetPosition(null);
        _draggedItem = GetDataGridRowFromEventSource(e.OriginalSource as DependencyObject)?.Item as WordFileItem;
    }

    private void FileGrid_PreviewMouseMove(object sender, System.Windows.Input.MouseEventArgs e)
    {
        if (e.LeftButton != MouseButtonState.Pressed || _draggedItem is null) return;

        var position = e.GetPosition(null);
        var movedFarEnough = Math.Abs(position.X - _dragStartPoint.X) > SystemParameters.MinimumHorizontalDragDistance ||
                             Math.Abs(position.Y - _dragStartPoint.Y) > SystemParameters.MinimumVerticalDragDistance;

        if (movedFarEnough)
        {
            DragDrop.DoDragDrop(FileGrid, _draggedItem, System.Windows.DragDropEffects.Move);
            _draggedItem = null;
        }
    }

    private void FileGrid_Drop(object sender, System.Windows.DragEventArgs e)
    {
        var droppedItem = e.Data.GetData(typeof(WordFileItem)) as WordFileItem;
        var targetItem = GetDataGridRowFromEventSource(e.OriginalSource as DependencyObject)?.Item as WordFileItem;

        if (droppedItem is null || targetItem is null || ReferenceEquals(droppedItem, targetItem))
            return;

        var oldIndex = _files.IndexOf(droppedItem);
        var newIndex = _files.IndexOf(targetItem);

        if (oldIndex < 0 || newIndex < 0) return;

        _files.Move(oldIndex, newIndex);
        ReindexFiles();
        FileGrid.SelectedItem = droppedItem;
        FileGrid.ScrollIntoView(droppedItem);
    }

    private bool ValidateMergeRequest(string outputFile)
    {
        if (_files.Count == 0)
        {
            System.Windows.MessageBox.Show(this, "Scan a folder and add at least one Word file before merging.", "No files to merge", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        if (string.IsNullOrWhiteSpace(outputFile))
        {
            System.Windows.MessageBox.Show(this, "Choose where to save the merged document.", "Output required", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        var extension = Path.GetExtension(outputFile);
        if (!extension.Equals(".docx", StringComparison.OrdinalIgnoreCase) && !extension.Equals(".doc", StringComparison.OrdinalIgnoreCase))
        {
            System.Windows.MessageBox.Show(this, "The output file must end with .docx or .doc.", "Invalid output file", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        var outputFullPath = Path.GetFullPath(outputFile);
        var outputMatchesInput = _files.Any(file => string.Equals(Path.GetFullPath(file.FullPath), outputFullPath, StringComparison.OrdinalIgnoreCase));
        if (outputMatchesInput)
        {
            System.Windows.MessageBox.Show(this, "The output file cannot also be one of the input files. Choose a different output path or remove it from the list.", "Output conflict", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        var missingFiles = _files.Where(file => !File.Exists(file.FullPath)).ToList();
        if (missingFiles.Count > 0)
        {
            System.Windows.MessageBox.Show(this, $"{missingFiles.Count} input file(s) no longer exist. Rescan the folder or remove missing files before merging.", "Missing input files", MessageBoxButton.OK, MessageBoxImage.Warning);
            return false;
        }

        return true;
    }

    private void MoveSelection(int direction)
    {
        var selected = GetSelectedItemsInCurrentOrder();
        if (selected.Count == 0) return;

        if (direction < 0)
        {
            foreach (var item in selected)
            {
                var index = _files.IndexOf(item);
                if (index > 0 && !selected.Contains(_files[index - 1]))
                {
                    _files.Move(index, index - 1);
                }
            }
        }
        else
        {
            for (var i = selected.Count - 1; i >= 0; i--)
            {
                var item = selected[i];
                var index = _files.IndexOf(item);
                if (index < _files.Count - 1 && !selected.Contains(_files[index + 1]))
                {
                    _files.Move(index, index + 1);
                }
            }
        }

        ReindexFiles();
        SelectItems(selected);
    }

    private List<WordFileItem> GetSelectedItemsInCurrentOrder()
    {
        var selectedSet = FileGrid.SelectedItems.OfType<WordFileItem>().ToHashSet();
        return _files.Where(selectedSet.Contains).ToList();
    }

    private void SelectItems(IEnumerable<WordFileItem> items)
    {
        FileGrid.SelectedItems.Clear();
        WordFileItem? first = null;

        foreach (var item in items)
        {
            FileGrid.SelectedItems.Add(item);
            first ??= item;
        }

        if (first is not null)
        {
            FileGrid.ScrollIntoView(first);
        }
    }

    private void ReplaceFiles(IEnumerable<WordFileItem> newOrder)
    {
        var items = newOrder.ToList();
        _files.Clear();

        foreach (var item in items)
        {
            _files.Add(item);
        }

        ReindexFiles();
        UpdateFileCount();
        StatusTextBlock.Text = "Order updated. Files will be merged top to bottom.";
    }

    private void ReindexFiles()
    {
        for (var index = 0; index < _files.Count; index++)
        {
            _files[index].Order = index + 1;
        }
    }

    private void UpdateFileCount()
    {
        CountTextBlock.Text = _files.Count == 1 ? "1 file" : $"{_files.Count} files";
        EmptyStatePanel.Visibility = _files.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
    }

    private void SetBusyState(bool isBusy)
    {
        BrowseFolderButton.IsEnabled = !isBusy;
        BrowseOutputButton.IsEnabled = !isBusy;
        ScanButton.IsEnabled = !isBusy;
        MergeButton.IsEnabled = !isBusy;
        CancelButton.IsEnabled = isBusy;
        FileGrid.IsEnabled = !isBusy;
        RootOnlyRadioButton.IsEnabled = !isBusy;
        RecursiveRadioButton.IsEnabled = !isBusy;
        FolderPathTextBox.IsEnabled = !isBusy;
        OutputPathTextBox.IsEnabled = !isBusy;
    }

    private void SetDefaultOutputPathIfEmpty(string sourceFolder)
    {
        if (!string.IsNullOrWhiteSpace(OutputPathTextBox.Text)) return;
        OutputPathTextBox.Text = Path.Combine(sourceFolder, GetSuggestedOutputFileName());
    }

    private static string GetSuggestedOutputFileName()
        => $"MergedWordDocument_{DateTime.Now:yyyyMMdd_HHmmss}.docx";

    private static IEnumerable<string> EnumerateWordFilesSafely(string rootFolder, bool recursive)
    {
        var folders = new Stack<string>();
        folders.Push(rootFolder);

        while (folders.Count > 0)
        {
            var currentFolder = folders.Pop();

            IEnumerable<string> files;
            try
            {
                files = Directory.EnumerateFiles(currentFolder);
            }
            catch
            {
                continue;
            }

            foreach (var file in files)
            {
                var fileName = Path.GetFileName(file);
                if (fileName.StartsWith("~$", StringComparison.OrdinalIgnoreCase))
                    continue;

                if (SupportedExtensions.Contains(Path.GetExtension(file)))
                    yield return file;
            }

            if (!recursive) continue;

            IEnumerable<string> childFolders;
            try
            {
                childFolders = Directory.EnumerateDirectories(currentFolder);
            }
            catch
            {
                continue;
            }

            foreach (var childFolder in childFolders)
            {
                folders.Push(childFolder);
            }
        }
    }

    private static DataGridRow? GetDataGridRowFromEventSource(DependencyObject? source)
    {
        while (source is not null and not DataGridRow)
        {
            source = VisualTreeHelper.GetParent(source);
        }

        return source as DataGridRow;
    }

    private static void OpenFile(string path)
    {
        var processStartInfo = new ProcessStartInfo(path)
        {
            UseShellExecute = true
        };

        Process.Start(processStartInfo);
    }
}
