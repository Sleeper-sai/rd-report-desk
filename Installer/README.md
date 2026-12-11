# Single-file installer source

The v1.1.0 setup wrapper embeds the complete ClickOnce publish ZIP. It checks the payload and runs the built-in Windows setup from its local cache. It does not change Windows certificate trust or security settings.

Run the following from the repository root in PowerShell. Supply a path to the .NET Framework-compatible Roslyn `csc.exe` from your Visual Studio installation.

```powershell
./Installer/Build-SingleInstaller.ps1 `
  -PayloadZip 'path/to/RD-Report-PDF-v1.1.0-Installer.zip' `
  -OutputDirectory 'Installer/output' `
  -Csc 'path/to/csc.exe'
```

The script creates the **unsigned** outer `Setup.exe`. The original v1.1.0 release was packaged and signed locally. A signing service that verifies origin will need the ClickOnce deployment and outer executable produced by an approved CI build. Sign the application and deployment manifests and the inner bootstrapper before packaging the ZIP, then sign the outer executable. Use a distinct cache version when changing the embedded payload for the same app version.
