param(
    [ValidateSet("Debug", "Release")]
    [string]$Configuration = "Release"
)

$ErrorActionPreference = "Stop"

dotnet restore .\WordFormatter.sln
dotnet build .\WordFormatter.sln -c $Configuration
