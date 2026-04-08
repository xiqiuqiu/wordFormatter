WordFormatter distribution package
===============================

Live add-in site:
https://wordformatter-addin.xiqiuqiu.workers.dev

How this package works:
1. Installs the production manifest into the current Windows user's Office developer registry.
2. Copies the manifest and launch document into %LOCALAPPDATA%\WordFormatterAddin.
3. Opens a prepared Word sideload document to launch Word and load the add-in.

Recommended usage:
1. Extract this ZIP to any local folder.
2. Double-click INSTALL_AND_LAUNCH.cmd.
3. If Word was already open and the add-in does not appear, close Word and run the launcher again.

Files in this package:
- INSTALL_AND_LAUNCH.cmd: visible one-click installer and launcher
- INSTALL_AND_LAUNCH.vbs: hidden launcher wrapper
- INSTALL_AND_LAUNCH.ps1: actual install logic
- UNINSTALL.cmd: remove the local registration
- UNINSTALL.ps1: actual uninstall logic
- manifest.xml: production manifest pointing to Cloudflare
- Launch-WordFormatter.docx: prepared Word sideload document

Notes:
- This is still an Office Web Add-in, not a standalone desktop EXE.
- The add-in UI is served from Cloudflare, so the internet connection must allow access to the deployed site.
- For large-scale rollout, Microsoft 365 Admin Center centralized deployment is still the better option.
