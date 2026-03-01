# TestProtocol-Generator

`TestProtocol-Generator` is a Windows desktop utility that reformats exported Word test case documents into a cleaner, standardized test protocol layout.

It uses Windows Forms for file selection and the Open XML SDK to edit `.docx` files in place.

## What It Does

- Accepts one or more `.docx` test case files.
- Removes exported content the team considered noise, including the leading table and image spacer paragraphs.
- Normalizes paragraph and run formatting across the document.
- Updates test case tables by adjusting borders, spacing, heading formatting, and row numbering.
- Writes a simple execution-time log beside the built executable.

## Repository Layout

```text
.
|-- src/WordFormatter/        # Windows Forms application source
|-- releases/ver1.0/          # Legacy checked-in v1.0 packaged output and sample data
|-- docs/                     # Supporting documentation
|-- WordFormatter.sln         # Visual Studio solution
|-- build.ps1                 # Local restore/build helper
|-- .gitignore
|-- LICENSE
`-- .travis.yml               # Legacy CI definition, updated for current layout
```

## Requirements

- Windows
- .NET 6 SDK or newer
- Microsoft Word is not required because the tool edits `.docx` files through Open XML

This repository currently contains source only for the formatter. The machine used for this review has .NET runtimes installed but no SDK, so the project configuration was updated for a modern SDK-based build, but compilation still requires you to install an SDK locally.

## Build

From the repository root:

```powershell
./build.ps1
```

Equivalent manual commands:

```powershell
dotnet restore .\WordFormatter.sln
dotnet build .\WordFormatter.sln -c Release
```

## Run

After building:

```powershell
dotnet run --project .\src\WordFormatter\WordFormatter.csproj
```

Or launch the generated executable from:

```text
src/WordFormatter/bin/Release/net6.0-windows/
```

## Input And Output Behavior

- The app prompts you to choose one or more `.docx` files.
- It edits the selected files directly.
- It does not currently write a separate output file for the formatted document.
- A `log.txt` file is written next to the executable with the elapsed formatting time.

## Known Limitations

- The document transformation logic assumes a very specific exported Word structure.
- Many operations rely on `First()` and direct child access, so unexpected document shapes can still fail at runtime.
- The app is Windows-only because it uses Windows Forms.
- The legacy `releases/ver1.0` folder is preserved as a historical packaged snapshot, not as a build source.

## License

This repository is licensed under the MIT License. See [LICENSE](LICENSE).
