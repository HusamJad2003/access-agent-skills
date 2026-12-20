# Native Arabic RTL Mirroring, Font Metrics & BiDi Safety

## Mirroring Checklist (LTR ↔ Arabic RTL)
1. Form/Report Property **`Orientation`**: `Right-to-Left` (moves record navigation, scrollbar, and labels cleanly right!).
2. **Command Buttons & Labels:** Single active display language loaded from `tbl_i18n` (`Key | AR | EN`) via `Form_Load` helper!
3. **Separate Label & Blank/Date Controls:** Avoid `"التاريخ: ___/___/2026"` in 1 label — put label right (`RTL`) and date blank left (`LTR`, `2026 / ___ / ___`).
4. **Western Digits (`0–9`):** Standardize numeric ledgers, barcodes & reports in Western `0–9` so OCR/POS/Excel export never mis-parses Eastern Arabic-Indic digits.
