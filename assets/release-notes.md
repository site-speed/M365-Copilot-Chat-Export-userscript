# M365 Copilot Chat Conversation Exporter v1.0.46

Moves the exporter panel to the top-right so it stays clear of Copilot's send control, and makes the minimized chip appear where the minimize button was.

## What it does

Exports the current Microsoft 365 work/school Copilot Chat conversation as readable Markdown and a raw JSON companion Markdown file.

The panel now sits just below Copilot's Share and Settings icons, clear of the scrollbar and the send button. Minimizing it replaces the title-row button in place with a compact `M365 Export` chip; clicking the chip restores the full panel.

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

- The panel no longer sits in the bottom-right corner, so it cannot cover Copilot's send button.
- The minimized chip lands on the minimize button's position and stays inset from the window edge, clear of the scrollbar.
- The minimized state is remembered across page refreshes.
- Runs on `copilot.cloud.microsoft` as well as the legacy Microsoft 365 Copilot Chat hosts.
- Confirm the update in Tampermonkey or Violentmonkey, then refresh the Copilot Chat tab.
- Exported files may contain sensitive work data and should be handled carefully.
