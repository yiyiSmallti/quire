---
name: quire-office
description: Read, create, edit and preview Word, Excel and PowerPoint documents with Quire.
---

Office files (.docx, .xlsx, .pptx) are zip archives. Read them with `office_read`, create them with `docx_create`, `xlsx_create` or `pptx_create`, and change them with `docx_edit`, `xlsx_edit` or `pptx_edit`. Read a file before editing it so refs are current. Use `office_preview` to open the Alcove preview. All file and image paths must stay inside the workspace. Read-only workspaces permit reading and previewing only. User annotations arrive with the next message from Alcove; treat their text as user context and check current refs when the document has changed.
