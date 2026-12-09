# M365 Copilot Chat Conversation Exporter v1.0.47

Adds a sign-in check so Export is only offered when the signed-in account can read Microsoft 365 Copilot, and a personal Microsoft account gets a work or school sign-in message instead of a failed export.

## What it does

Exports the current Microsoft 365 work/school Copilot Chat conversation as readable Markdown and a raw JSON companion Markdown file.

Before offering Export, the panel checks whether the signed-in account has Microsoft 365 Copilot access. A personal Microsoft account shows a work or school account requirement and Export stays disabled. An unreadable or incomplete sign-in state does not block Export, so a temporary token-cache problem cannot disable a working work or school session. Error messages no longer include internal token audience values.

## Install

Install from GreasyFork:

```text
https://greasyfork.org/en/scripts/577806-m365-copilot-chat-conversation-exporter
```

## Source and support

Source and support are available from the public userscript repository:

```text
https://github.com/site-speed/M365-Copilot-Chat-Export-userscript
```

## Notes

- A work or school account with Microsoft 365 Copilot access is required for export.
- A personal Microsoft account is detected and blocked with sign-in guidance instead of a failed export.
- The panel sits in the top-right corner, clear of Copilot's send control, and the minimized chip can be restored from the same position.
- The minimized state is remembered across page refreshes.
- Runs on `copilot.cloud.microsoft` as well as the legacy Microsoft 365 Copilot Chat hosts.
- Confirm the update in Tampermonkey or Violentmonkey, then refresh the Copilot Chat tab.
- Exported files may contain sensitive work data and should be handled carefully.
