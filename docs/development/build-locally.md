---
layout: page
title: Build SPGo Locally
---

# Build the current checkout

Run from the repository root with Node.js/npm and VS Code available:

```powershell
npm ci
npm run compile
npm run webpack
npm run lint
```

The scripts above are declared in package.json. compile uses TypeScript;
webpack creates the development bundle; vscode:prepublish uses production mode.
The extension entrypoint is dist/src/extension.js. There is no npm test script.

For VSIX packaging, use an approved VS Code extension packaging tool compatible
with this checkout, then install the resulting package through VS Code. The
packaging tool is not declared as a script here. Do not assume an old globally
installed vsce or an upstream master branch is the local source of truth.

Debug the extension with VS Code's Extension Development Host. Point outFiles
to dist/**/*.js, matching tsconfig.json, and preLaunchTask to npm: compile.

Installing/running this extension may connect to SharePoint. Confirm the target
site and keep publishingScope None until an upload is intended. Authentication
and publishing were not exercised by the documentation review of 2026-09-26.
