# WRP-text

WRP-text is a small, local Windows desktop word processor. It uses the Windows PowerShell 5.1 and WPF components included with Windows; no account, subscription, or network connection is required.

## Run

Double-click `WRP-text.exe`. You can also drag a `.docx`, `.rtf`, or `.wrp` file onto the app to open it. `启动 WRP-text.cmd` remains available as a script-based launcher.

## Included in this first release

- Rich-text editing with undo/redo, cut/copy/paste, spell checking, font and size selection, bold/italic/underline, paragraph alignment, and bulleted lists.
- Open and save RTF, open and save WRP-text's private `.wrp` format, and DOCX import/export with paragraphs, common text formatting, lists, tables, and inline images.
- The window asks whether to save unsaved edits when closing. Choosing **Yes** opens Save As so you can select `.wrp`, `.docx`, or `.rtf`.
- Familiar shortcuts: Ctrl+N, Ctrl+O, Ctrl+S, Ctrl+B, Ctrl+I, and Ctrl+U.

## Format notes

`.wrp` is a private WRP-text format: a version header and a Base64-encoded RTF document. It is not a WPS file format.

DOCX interoperability now preserves ordinary paragraphs, common text formatting, lists, tables, inline images, page size, and margins. Password-encrypted DOCX files are not supported. Advanced Word features such as headers/footers, tracked changes, footnotes, charts, and complex layouts are not yet implemented; content using those features may not round-trip faithfully. RTF import retries through Windows RichEdit when WPF cannot parse a file and warns if that normalization was needed.

`WRP-text.exe` embeds the editor script and extracts it to the current user's Local AppData folder when launched. It uses the Windows PowerShell 5.1 and WPF components included with Windows.
