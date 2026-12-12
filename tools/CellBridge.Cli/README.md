# CellBridge CLI

CellBridge CLI opens and edits Office documents through CellBridge and can run
document synchronization diagnostics. It requires .NET 11.

```sh
dotnet tool install --global CellBridge.Cli --prerelease
cellbridge --help
```

The `--wam` sign-in option requires Windows 10 version 2004 or later. See the
[CLI guide](https://github.com/PatrickMatthiesen/cellbridge/blob/main/docs/demo-library.md#build-and-install-the-document-cli)
for commands and authentication examples.
