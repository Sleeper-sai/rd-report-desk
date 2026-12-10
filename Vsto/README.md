# Build and deploy RD Report PDF

Open [RdReportVsto.csproj](RdReportVsto.csproj) in Visual Studio with the **Office/SharePoint development** workload and the **.NET Framework 4.8 targeting pack**. Restore NuGet packages before building. The target machine needs Windows desktop Excel and the Visual Studio Tools for Office Runtime.

## Local development

Use a code-signing certificate available to your Windows account. From a Visual Studio Developer Command Prompt, run this command in the project directory with your certificate's thumbprint.

```powershell
MSBuild.exe RdReportVsto.csproj /restore /p:Configuration=Release /p:SignManifests=true /p:ManifestCertificateThumbprint=YOUR_CERTIFICATE_THUMBPRINT
```

For repeated builds or Visual Studio debugging, optionally create a local `Signing.local.props` file beside the project.

```xml
<Project xmlns="http://schemas.microsoft.com/developer/msbuild/2003">
  <PropertyGroup>
    <ManifestCertificateThumbprint>YOUR_CERTIFICATE_THUMBPRINT</ManifestCertificateThumbprint>
  </PropertyGroup>
</Project>
```

The build creates the signed VSTO manifests in the output directory and registers the development add-in for the current user. Restart Excel after rebuilding, or restart the Visual Studio debug session if you launched Excel from Visual Studio.

## Deployment

Configure Visual Studio **Publish** with a certificate trusted by your organization. Distribute the complete published deployment together, including the manifests and dependencies. The project restores PDFsharp-GDI to enforce A4 dimensions for monthly analytics.

Keep private keys, signing overrides, report workbooks, and test exports outside the Git history. The root ignore file uses an allowlist for tracked project files.
