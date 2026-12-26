---
layout: page
title: NTLM Authentication
---

> Implementation reference for this checkout, not a guarantee of tenant support.
> Confirm the authentication policy before connecting; never disable TLS or
> store credentials in versioned configuration. See the [project README](../../README.md).


NTLM authentication is commonly used in corporate and on-premise SharePoint instances. Your username will be formatted as a domain login (e.g. `domain\username`) when prompted for login credentials.

## Additional Configuration

To specify NTLM authentication, set the `authenticationType` property to `NTLM` in your `SPGo.json` file, or by selecting the "NTLM" option when configuring your local environment with the `SPGO> Configure Workspace` command.

## Note: VSCode NTLM HTTP Proxy Error

asdf
