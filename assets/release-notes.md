# M365 Copilot Chat Conversation Exporter v1.0.44

Adds a minimize control so the exporter panel can get out of the way while you use Copilot Chat.

## What it does

Exports the current Microsoft 365 work/school Copilot Chat conversation as readable Markdown and a raw JSON companion Markdown file.

The panel can now be minimized from its header. When minimized, it becomes a small `M365 Export` chip at the right edge of the window, leaving Copilot's submit and stop controls unobstructed.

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

- Use the `–` button in the panel header to minimize the exporter, then the `M365 Export` chip to restore it.
- The minimized state is remembered across page refreshes.
- Runs on `copilot.cloud.microsoft` as well as the legacy Microsoft 365 Copilot Chat hosts.
- Confirm the update in Tampermonkey or Violentmonkey, then refresh the Copilot Chat tab.
- Exported files may contain sensitive work data and should be handled carefully.
