# A Release ships the embed build, not the Nuitka build

A Release contains only `autoemed-<version>-embed.zip`, built by `build_embed.ps1` on a GitHub Windows runner. The Nuitka build (`build_app.ps1`, the `nuitka-project:` comments in `main.py`) stays for local use, but no Release uses it. On a runner, Nuitka must download MinGW and UPX, takes much longer, and makes a packed executable that antivirus software on clinic PCs flags more often. The embed build needs no compiler and runs the same Python source that the Quality Gates test.

## Consequences

- The operator starts the app with `autoemed.bat`, not `autoemed.exe`.
- The `nuitka-project:` comments in `main.py` do not affect a Release.
- Old Release assets (`app.zip`, `version.txt`) are not built again; no code reads them.
