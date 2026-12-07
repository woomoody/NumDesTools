# Conflict Manager context-menu MSI

This packaging project creates a per-machine MSI for the NumDesTools Scanner conflict manager.

## Output and automation

The MSI is written to `NumDesTools\packFromBin\NumDesTools-ConflictManager-ContextMenu.msi`.

- `dotnet build NumDesTools.Scanner.csproj -c Release -p:EnablePackaging=true` publishes a self-contained win-x64 Scanner into the project's ignored `obj` staging directory, then builds the MSI.
- `dotnet publish ... -p:PublishSingleFile=true -p:EnablePackaging=true` builds the MSI from that publish output. The existing `packFromBin\PublishScanner.bat` therefore also produces the MSI.
- Debug builds do not package.

`ConflictMenuMsiVersion` in `NumDesTools.Scanner.csproj` is the MSI's internal version. Increase it for each release; the stable UpgradeCode in the WiX source lets a higher-version MSI upgrade the prior installation. The filename does not include the version, so a new package replaces the previous one at the same path.

## Installed behavior

The all-users installer registers **NumDesTools：解决 XLSX 冲突** for files, folders, and folder backgrounds under HKLM. It requires administrator approval. Windows 11 may show the classic registry item under **Show more options**.

The launcher resolves the Git root from the clicked path, checks for conflicts handled by the Scanner, lists staged files and requires confirmation before launching. The Scanner retains its existing behavior of automatically handling some `.xll`/`#` conflicts and attempting a commit after all conflicts are resolved. Git for Windows must be available on `PATH`.

The Scanner is published self-contained, so the target machine does not need the .NET Desktop Runtime. MSI uninstall is available through Windows Installed Apps. Updates are delivered by running a higher-version MSI; there is no online update service.

WiX project uses the pinned `WixToolset.Sdk` 4.0.5 NuGet package.
