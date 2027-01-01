Quoin V is a VBA inspector and sandbox. It works offline, and your workbook file is never changed.

**0.2.1** fixes runs stopping with “Stopped after” while the engine was still loading.

**Install:** Windows `x64-setup.exe`, macOS `.dmg` (Apple Silicon), Linux `.AppImage`, `.deb` or `.rpm`. The installers are unsigned: on Windows choose "More info", then "Run anyway". On macOS, right-click the app and choose Open, or allow it in System Settings, Privacy & Security.

**Known limits**
- Results are not yet verified against Excel. A first run of `excel/QuoinCheck.bas` reported 4 differences in 79 cases, still to be investigated.
- Only a subset of VBA runs. Preflight lists what is unsupported.
- The installers are built automatically and have not yet been tried on a real computer.
