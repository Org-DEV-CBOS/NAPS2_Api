# Publishing a portable build

This fork is deployed to client machines as a portable folder: a self-contained app plus a `Data`
folder that holds all config, profiles, temp files, recovery data and logs. Nothing is installed and
nothing is written outside the folder, so no admin rights are needed.

## Prerequisites

- .NET 10 SDK
- .NET Framework 4.6.2 targeting pack, for `NAPS2.Portable.exe` (included with Visual Studio). If you
  don't have it, skip step 2 and launch `App\NAPS2.exe` directly.
- Access to our private package `Cbos.FileProcessing`, which compresses the scans. Ask for read access to
  the package, create a GitHub classic token with only the `read:packages` scope, and run this once. Never
  commit the token, because this repository is public.

  ```powershell
  dotnet nuget add source https://nuget.pkg.github.com/Org-DEV-CBOS/index.json --name cbos --username YOUR_GITHUB_NAME --password YOUR_TOKEN
  ```

## Layout

```
<dest>\
  NAPS2.Portable.exe    <- launcher, starts App\NAPS2.exe
  App\                  <- the app, self-contained (no .NET runtime needed on the target machine)
  Data\                 <- config, profiles, temp, recovery, logs
```

`Data` must be a *sibling* of `App`, because that's where the app looks for it.

## Steps

Run from the repository root. The result is about 200 MB.

```powershell
$dest = "$([Environment]::GetFolderPath('Desktop'))\Naps Portable"

# 1. The app
dotnet publish NAPS2.App.WinForms -c Release-Zip -r win-x64 -f net10.0-windows -o "$dest\App" `
    /p:DebugType=None /p:DebugSymbols=false

# 2. The launcher
dotnet build NAPS2.App.PortableLauncher -c Release -f net462
Copy-Item NAPS2.App.PortableLauncher\bin\Release\net462\NAPS2.Portable.exe $dest -Force

# 3. The (empty) data folder
New-Item -ItemType Directory "$dest\Data" -Force
```

For `win-arm64`, change the `-r` argument in step 1.

## Why `-c Release-Zip`

That configuration is what makes the build portable. It sets the `ZIP` compilation constant (see the
`Release-Zip` `PropertyGroup` in `NAPS2.Lib/NAPS2.Lib.csproj`), which switches `Paths` over to
storing application data next to the app instead of in `%APPDATA%\NAPS2`:

```csharp
#if ZIP
    AppDataPath = Path.Combine(ExecutablePath, "..", "Data");
```

Publishing with plain `-c Release` produces a working app, but it writes to `%APPDATA%\NAPS2` and is
not portable.

If the `Data` folder turns out not to be writable by the user running the app, `Paths` falls back to
`%APPDATA%\NAPS2` rather than failing to start. That's a safety net for bad install locations, not
something to rely on — a fallback means the user gets an empty config and has to recreate their scan
profile.

## Verifying before you ship it

Launch `App\NAPS2.exe` and check that `Data` fills up with `config.xml`, `temp`, `recovery`, `jit`
and `components`. If `Data` stays empty and `%APPDATA%\NAPS2` gets written instead, the destination
isn't writable and the fallback described above kicked in.

To confirm the local API is listening:

```powershell
Get-NetTCPConnection -LocalPort 8765
```

## Deploying to a client machine

- Copy the whole folder. Put it somewhere the user can write, e.g. their Desktop or
  `%LOCALAPPDATA%`. Avoid `Program Files`.
- Port 8765 must be free. If it isn't, the app still starts but the API won't work, and the reason is
  logged to `Data\errorlog.txt`.
- `Data` starts empty, so the user creates a scan profile on first run.
- For scanner troubleshooting, tick "Enable debug logging" in the About dialog and reproduce the
  problem. Detail lands in `Data\debuglog.txt`, errors in `Data\errorlog.txt`.

## Optional: the 32-bit worker

`NAPS2.Worker.exe` is a 32-bit helper process needed for TWAIN scanning and for the WIA 1.0 native
UI. The steps above don't include it. To add it:

```powershell
dotnet publish NAPS2.App.Worker -c Release-Zip -f net10.0-windows -o "$dest\_worker"
Copy-Item "$dest\_worker\NAPS2.Worker.exe" "$dest\App" -Force
Remove-Item -Recurse "$dest\_worker"
```

The app looks for it beside `NAPS2.exe` and in an `App\lib` subfolder (see
`WorkerFactory.CreateDefault`).

## Relationship to the upstream packaging tools

Upstream builds the official portable zip with `n2 package -p zip`
(`NAPS2.Tools/Project/Packaging/ZipArchivePackager.cs`). That produces the same `NAPS2.Portable.exe`
+ `App\` + `Data\` structure, and additionally includes the 32-bit worker, moves the DLLs into
`App\lib` by patching the exes, and code-signs the contents. The manual steps above skip all of that
and are enough for internal deployment.

Note that `NAPS2.App.WinForms/Properties/PublishProfiles/FolderProfile.pubxml` also exists for
publishing from Visual Studio. It has a hard-coded output path and publishes the app *flat* into that
folder, which means `Data` ends up as a sibling of the publish folder rather than inside a portable
root. The steps above are preferred.
