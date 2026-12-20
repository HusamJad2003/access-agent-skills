---
name: access-arabic-rtl-and-theme-design
description: "Engineer native Arabic RTL & bilingual Microsoft Access UIs: Form/Report Orientation, Segoe UI typography, 60-30-10 palettes, WCAG AA contrast, BiDi-safe IDs/dates, and ChrW$."
---

# access-arabic-rtl-and-theme-design

Engineer native Arabic RTL & bilingual Microsoft Access UIs: Form/Report Orientation, Segoe UI typography, 60-30-10 palettes, WCAG AA contrast, BiDi-safe IDs/dates, and ChrW$.

## Hard Engineering Guards
- **ALWAYS:** Set **`Orientation = Right-to-Left`** on Arabic Forms & Reports, **`ReadingOrder = Right-to-Left`** on prose controls, and **`ReadingOrder = Left-to-Right`** on IDs, IBANs, dates (`yyyy-mm-dd`), emails & phone numbers!
- **ALWAYS:** Use **`Segoe UI`** or **`Arial`** (`+2–3 pt` taller control heights than English for Arabic diacritics/descenders: min **`0.28–0.32 in`**!).
- **NEVER:** Mix `Arabic / English` slash clutter across every button/label on active clerk screens, or hardcode raw Arabic literals inside `.bas` files that corrupt on non-Arabic Windows locales (use `ChrW$()` or `tbl_i18n`!).
- **Verify:** Colons, parentheses, negative signs (`-75.00`) and dates render cleanly in Print Preview & PDF!

## Full References
- [rtl-layout-fonts-and-bidi-rules.md](./references/rtl-layout-fonts-and-bidi-rules.md) — Native Arabic RTL Mirroring, Font Metrics & BiDi Safety
- [color-tokens-wcag-and-flat-ui.md](./references/color-tokens-wcag-and-flat-ui.md) — Executive 60-30-10 Palettes, Flat Controls & Status Badges
