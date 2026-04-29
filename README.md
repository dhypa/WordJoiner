# Word Joiner

A Windows WPF desktop app that scans a folder for Word files and merges them into a single Word document in a user-defined order.

<img width="1920" height="1040" alt="image" src="https://github.com/user-attachments/assets/06a34ffa-b7c2-4815-8989-bef28411a430" />


## Features

- Choose any source folder.
- Scan root level only or include all subfolders recursively.
- Detects `.docx`, `.doc`, `.docm`, and `.rtf` files.
- Reorder merge sequence by dragging rows, moving rows up/down, moving to top/bottom, or sorting A-Z/Z-A.
- Choose the output `.docx` or `.doc` file path.
- Optional page break between each merged document.
- Optional automatic opening of the merged file after completion.
- Uses a background STA thread so the UI remains responsive while Word performs the merge.

## Requirements

- Windows.
- Microsoft Word installed and licensed on the machine running the app.
- .NET 8 SDK for building from source.

This app uses `Microsoft.Office.Interop.Word`, so it automates the locally installed Word desktop application. It is intended for an interactive desktop app, not a server/background service.

## Build and run

From the folder containing `WordJoiner.sln`:

```powershell
dotnet restore
dotnet build -c Release
dotnet run --project .\WordJoiner\WordJoiner.csproj
```

To publish a Windows executable:

```powershell
dotnet publish .\WordJoiner\WordJoiner.csproj -c Release -r win-x64 --self-contained false
```

The published files will be under:

```text
WordJoiner\bin\Release\net8.0-windows\win-x64\publish
```

## Usage

1. Launch the app.
2. Pick a source folder.
3. Tick **Include subfolders / recursive scan** if needed.
4. Click **Scan**.
5. Reorder the files in the table. They merge from top to bottom.
6. Choose the output file path.
7. Click **Merge Documents**.

## Notes

- Close documents in Word before merging if Word reports that a file is locked.
- Password-protected or corrupted files may fail to insert.
- Word temporary lock files beginning with `~$` are ignored.
- Very complex documents with conflicting styles/sections may need manual review after merging, because Word handles the formatting import.
