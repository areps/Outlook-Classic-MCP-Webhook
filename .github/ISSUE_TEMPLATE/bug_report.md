---
name: Bug report
about: Report an MCP, discovery, calendar, or webhook problem
title: ''
labels: ''
assignees: ''
---

**Describe the bug**
A clear and concise description of what went wrong.

**Component**
- [ ] MCP server / Outlook tools
- [ ] Mailbox, PST, archive, or calendar discovery
- [ ] Cross-mailbox search or reply evidence
- [ ] OpenBot webhook companion
- [ ] Agent skill or documentation

**To reproduce**
1. Tool/command and arguments used (remove private data).
2. Relevant folder path shape, e.g. `Store/Inbox`, not real addresses.
3. What happened and what you expected.

**Environment**
- Windows version:
- Outlook version / Microsoft 365 or standalone:
- Python version:
- `uv --version`:
- MCP client or `outlook-mcp-openbot` command:
- Version/commit:

**Logs**
Attach relevant lines from the MCP client or
`%LOCALAPPDATA%\OutlookClassicMCPWebhook\bridge.log`. Redact email addresses,
subjects, webhook URLs, and secrets.

**Expected behavior**
What should have happened?

**Additional context**
Anything else that helps, without mailbox contents or signing secrets.