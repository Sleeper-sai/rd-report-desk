# RD Report PDF for Excel

Version 1.1.0

RD Report PDF is a C# VSTO add-in for Windows desktop Excel. It splits RD Installment Reports into PDF pages by E-Banking reference and exports monthly analytics as an A4 PDF or a filterable Excel workbook. The monthly workflow includes duplicate review and reconciliation before saving.

- [User guide](USER-GUIDE.md) for installation, PDF exports, monthly analytics, and duplicate review
- [Build and deployment](Vsto/README.md) for building and signing the VSTO project
- [Single-file installer source](Installer/README.md) and [Code signing policy](CODE-SIGNING-POLICY.md)

## License

RD Report PDF source and documentation are available under the [MIT License](LICENSE). Bundled dependencies retain their own license terms.

The Git repository contains source and documentation. Report workbooks, exported PDFs, local settings, signing keys, legacy Excel add-ins, and generated build files are excluded. The root `.gitignore` lists the reviewed files eligible for tracking.
