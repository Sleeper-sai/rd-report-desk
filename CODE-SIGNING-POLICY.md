# Code signing policy

## Status

RD Report PDF is preparing an application for the SignPath Foundation program. The existing v1.1.0 installer uses a self-signed development certificate.

## Roles and release approval

- Repository owner, maintainer, and intended signing approver: [Sleeper-sai](https://github.com/Sleeper-sai).
- Changes from outside contributors will be reviewed by the maintainer.
- Production signing requests will require manual approval by the maintainer. Release candidates submitted to the Foundation will come from the public repository and its approved build workflow.

## Privacy

The add-in reads reports and writes exports locally in Excel. It does not upload workbooks, send analytics, or require an online account. The installer may download missing .NET or VSTO prerequisites from Microsoft. Existing installer packages include Microsoft VSTO components and third-party notices. SignPath will receive release build artifacts for signing if the project is accepted. Report data and private signing keys are excluded from the repository and release artifacts.

## Installing and removing the add-in

See the [User Guide](USER-GUIDE.md) for installation and uninstallation instructions. Current installers use the standard Microsoft ClickOnce installation process.
