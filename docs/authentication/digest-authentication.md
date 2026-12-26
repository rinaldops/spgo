---
layout: page
title: Digest Authentication
---

> Implementation reference for this checkout, not a guarantee of tenant support.
> Confirm the authentication policy before connecting; never disable TLS or
> store credentials in versioned configuration. See the [project README](../../README.md).


Digest authentication is commonly used by SharePoint Online (Office 365). Your username will take the format of an email address when prompted for login credentials.

## Additional Configuration

To specify Digest authentication, set the `authenticationType` property to `Digest` in your `SPGo.json` file, or by selecting the "Digest" option when configuring your local environment with the `SPGO> Configure Workspace` command.
