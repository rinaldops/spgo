---
layout: page
title: Advanced publishing scenarios
---

This page collects a few common patterns for publishing files that are **not** in the default `src` directory (for example, bundled/minified outputs).

It documents supported configuration options (`publishWorkspaceOptions`) and does not run any publishing itself.

## Scenario 1: Publishing bundled outputs

These files are often found in a separate folder outside of the default `src` directory (for example, `dist/`).

## Scenario 2: Publishing a specific subset

By default, the [publishWorkspace command](/spgo/commands/publish-workspace) will publish all files in the `src` directory. There are times where you may want to only publish a specific subset of files, or you may want to publish to a different folder than you have mapped in your local `src` directory.

### Publish all Minified Files

Using [glob notation](https://en.wikipedia.org/wiki/Glob_(programming)){:target="_blank"} to only publish files which have been minified. _note: this assumes your minified files are named `<filename>.min.<ext>`._

```json
    "publishWorkspaceOptions": {
        "globPattern" : "/**/*.min.*"
    }
```

### Publish all Files to a Specific Folder

```json
    "publishWorkspaceOptions": {
        "destinationFolder" : "/SiteAssets/project",
    }
```
