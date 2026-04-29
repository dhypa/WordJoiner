using System.ComponentModel;
using System.IO;
using System.Runtime.CompilerServices;

namespace WordJoiner;

public sealed class WordFileItem : INotifyPropertyChanged
{
    private int _order;

    public WordFileItem(string fullPath, int order)
    {
        FullPath = fullPath;
        _order = order;
    }

    public int Order
    {
        get => _order;
        set
        {
            if (_order == value) return;
            _order = value;
            OnPropertyChanged();
        }
    }

    public string FullPath { get; }
    public string Name => Path.GetFileName(FullPath);
    public string Folder => Path.GetDirectoryName(FullPath) ?? string.Empty;
    public string Extension => Path.GetExtension(FullPath);

    public event PropertyChangedEventHandler? PropertyChanged;

    private void OnPropertyChanged([CallerMemberName] string? propertyName = null)
        => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
}
