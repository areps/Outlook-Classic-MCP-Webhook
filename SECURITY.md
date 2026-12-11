# Security Policy

## Supported versions

| Version | Supported |
| ------- | --------- |
| 0.4.x   | Yes       |
| < 0.4   | No        |

This fork is developed independently from the upstream project. Security fixes
are applied to the current `main` branch of
`areps/Outlook-Classic-MCP-Webhook`.

## Reporting a vulnerability

Please report suspected vulnerabilities privately through the repository's
**Security** tab using GitHub's private vulnerability reporting, if available.
If that is not available, open an issue with a minimal description and no
exploit details, secrets, mailbox contents, or personal data, and ask for a
private contact channel.

Include:

- affected version or commit;
- Windows and Outlook versions;
- whether the issue affects the MCP server, webhook watcher, or both;
- reproduction steps that do not expose real mail, PST contents, webhook URLs,
  or signing secrets.

## Handling webhook secrets

The OpenBot webhook secret is sensitive. Store it with
`outlook-mcp-openbot set-secret` (Windows Credential Manager) or a user-only
environment variable. Never commit `.env`, webhook URLs, `whsec_...` secrets,
or SQLite queue files. Rotate the OpenBot routine secret if it is exposed.