---
name: access-forms-subforms-and-app-shell
description: "Build desktop-class Microsoft Access app shells: Navigation Forms, Master/Detail Subforms, continuous datasheets, unbound live search, Tab Order, dialogs, and startup UX."
---

# access-forms-subforms-and-app-shell

Build desktop-class Microsoft Access app shells: Navigation Forms, Master/Detail Subforms, continuous datasheets, unbound live search, Tab Order, dialogs, and startup UX.

## Hard Engineering Guards
- **ALWAYS:** Use **`Main Form + Subform`** (`LinkMasterFields` / `LinkChildFields`) for header/line documents (Invoice + Lines, Shift + Denominations!).
- **ALWAYS:** Set logical **`Tab Order`**, explicit **`Default` (`Enter`) / `Cancel` (`Esc`)**, `AllowEdits`/`AllowDeletions` role gates, and a safe **Admin Shift-bypass / Restore Ribbon** recovery path.
- **NEVER:** Bind heavy startup dashboard forms to un-filtered `100K`-row tables (slow LAN load — default `WHERE 1=0` until user searches or filter to last 30 days!).
- **Verify:** Zero `#Name?`/`#Error` controls, clean resizing (`Anchor` Top/Right/Stretch), `RecordSelectors`/`NavigationButtons` styled intentionally.

## Full References
- [navigation-shell-and-subforms.md](./references/navigation-shell-and-subforms.md) — App Shell Architecture, Subforms & Unbound SearchUX
- [validation-dirty-save-and-ux.md](./references/validation-dirty-save-and-ux.md) — Form BeforeUpdate Validation, Dirty Prompts & Modal Dialogs
