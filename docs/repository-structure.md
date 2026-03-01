# Repository Structure

## Source Of Truth

- `src/WordFormatter/` contains the application source and project file.
- `WordFormatter.sln` remains at the repository root for standard IDE and CLI workflows.

## Legacy Assets

- `releases/ver1.0/` contains the historical packaged build and sample data that were previously stored at the root.
- Treat that folder as a reference snapshot, not as active source code.

## Build Flow

1. Restore dependencies with `dotnet restore`.
2. Build the solution with `dotnet build -c Release`.
3. Run the app from the project or from the generated executable in `bin/Release`.
