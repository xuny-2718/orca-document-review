# Orca Document Review

**English** · [简体中文](README.zh-CN.md)

Open a Word document or PowerPoint presentation in Orca, select what you want to change, and leave a comment. Your AI agent edits a copy so you can compare it with the original.

## Install

In Orca 1.4.317 or later, go to **Settings → Plugins**, search for **Document Review**, and install and enable it. You can also open the [Orca community listing](https://orca.dev/plugins/xuny-2718/orca-document-review).

The built-in preview works offline on Windows, macOS, and Linux without Office or Python. On Windows, the plugin uses the higher-fidelity Office preview when configured.

## Review a file

The plugin interface is in Chinese. The steps below include the labels you’ll see in Orca.

1. Open a local workspace. Click a `.docx` or `.pptx` link in chat, or open the file from **文档审阅** (Document Review) in the right sidebar.
2. Select text, click a chart element, or draw a box around an area. Click **提出修改要求** (Request changes), type a comment, and press Enter.
3. Add comments across pages or slides, then click **发送批注** (Send comments) to send them together. Use the arrow beside the button to choose a chat.
4. When your agent saves the copy, the preview switches to the revision. Use **修改前** (Before) and **修改后** (After) to check each change.

Click the comment count in chat to reopen the revision. The clock icon in the upper right opens version history.

## Sample comments

| Selection | Comment |
| --- | --- |
| A Word table cell | Change 92% to 95% and make it bold and red. |
| The denominator of an equation | Replace n with n−1 and keep the equation editable. |
| A bar in a PowerPoint chart | Make this bar red. Keep the other colors unchanged. |

Use an agent in Orca’s native chat with permission to read and write files. Previews and comments stay local until you send them. Once you send comments, the agent can read the full revision copy, selected text, and screenshots of the selected regions.

[Detailed setup guide (Chinese)](docs/INSTALL.md) · [Third-party dependencies (Chinese)](docs/DEPENDENCIES.md) · [MIT License](LICENSE)
