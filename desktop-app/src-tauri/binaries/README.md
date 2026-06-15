# Sidecar binaries

Place the published GradingAgent here for Tauri to bundle it.

Tauri requires the target-triple suffix on sidecar binaries:

```
binaries/GradingAgent-x86_64-pc-windows-msvc.exe
```

Build and copy from the grading-agent project (sibling of desktop-app):

```powershell
dotnet publish ../../grading-agent/GradingAgent.csproj -c Release -r win-x64 -p:PublishSingleFile=true
Copy-Item ../../grading-agent/bin/Release/net8.0-windows/win-x64/publish/GradingAgent.exe `
  binaries/GradingAgent-x86_64-pc-windows-msvc.exe
```

`tauri.conf.json` references it as `bundle.externalBin: ["binaries/GradingAgent"]`;
Tauri resolves the triple suffix automatically at build/run time.
