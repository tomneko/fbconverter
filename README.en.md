![fbconverter — Firebird Database Converter](assets/fbconverter-banner.png)

English | [Japanese](README.md)

# fbconverter

fbconverter is a Windows tool for migrating Firebird databases between versions. It reads the schema and data from the source database and creates a new database for the selected Firebird version. You can run conversions from the GUI, the command line, or a local MCP client over stdio.

## Download

Download the WIN32 or WIN64 ZIP from the [latest GitHub release](https://github.com/tomneko/fbconverter/releases/latest). Extract the entire archive, then run `fbconverter.exe`.

| Package | Included Firebird Embedded destinations |
| --- | --- |
| WIN32 | 1.5, 2.0, 2.1, 2.5, 3.0, 4.0, 5.0 |
| WIN64 | 2.1, 2.5, 3.0, 4.0, 5.0 |

You can select Firebird server versions 1.0, 1.5, 2.0, 2.1, 2.5, 3.0, 4.0, or 5.0 as the source. Firebird 1.0 was tested with 1.0.3.

The official Firebird 2.1.7 server does not include the [CORE-2095](https://github.com/FirebirdSQL/firebird/issues/2529) fix for `EUCJ_0208`. If you encounter this bug when migrating to Firebird 2.1, select the **patched Firebird 2.1.7 Embedded** bundled in both the WIN32 and WIN64 ZIPs as the destination. If the bug occurs on a Firebird 2.1 source server, the source server itself needs the fix.

## CLI

Open PowerShell in the extracted ZIP directory. This example migrates a database from a Firebird 2.5 server to Firebird 5.0 Embedded. `--source` is a path as seen by the source server, and `--destination` is the path of the new local database file.

```powershell
.\fbconverter.exe --convert --source C:\data\source.fdb --destination C:\data\migrated.fdb `
  --source-version 2.5 --destination-version 5.0 --source-host localhost `
  --source-charset SJIS_0208 --destination-charset UTF8 | Out-Host
$LASTEXITCODE
```

If the destination file already exists, fbconverter exits with code `2` and preserves the file. Set the source password with the `FBCONVERTER_SOURCE_PASSWORD` environment variable. [CLI options and logs](https://github.com/tomneko/fbconverter/wiki/English-v2#migrate-from-the-cli)

## MCP

Register the included `fbconverter_mcp.py` as a stdio server launched with `uv run --script` to call `convert_database` from an MCP client. It uses Python 3.11 or later, and `uv` downloads its dependencies on first launch. It runs the `fbconverter.exe` in the same directory. Set the `FBCONVERTER_EXE` environment variable to use another location. [MCP configuration and tool arguments](https://github.com/tomneko/fbconverter/wiki/English-v2#use-an-mcp-client)

## Development

Build the Win32 and Win64 Release configurations with Delphi 13.1. Dependencies include Zeos 8.0-patches r8528 with the Firebird 1.0.3 compatibility patch, and AsyncCalls at commit `dd26254`. [Build instructions and validation notes (Japanese)](dev_docs/ARCHITECTURE.md) · [v2.0 English guide](https://github.com/tomneko/fbconverter/wiki/English-v2)

For Delphi implementation examples, start with the [source overview (Japanese)](dev_docs/ARCHITECTURE.md#ソースの構成), `TFBExtractor` in [uFBExtract.pas](Source/uFBExtract.pas) for schema and data extraction, and `TfrmMain.ProcessConvert` in [frmuMain.pas](Source/frmuMain.pas) for conversion control.

fbconverter is released under the [MIT License](LICENSE). The release ZIPs include dependency licenses, corresponding source code for fbconverter and the patched DLLs, and build instructions.
