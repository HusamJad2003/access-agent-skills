# Executive 60-30-10 Palettes, WCAG AA Contrast & Flat Controls

## 1. Access Flat Modern Theme (`60-30-10` Balance + Explicit Hex)
- **60% Canvas & Open Space:** `#F8FAFC` (Slate 50 canvas) / `#FFFFFF` (Pure White data cards & inputs, hairline `#CBD5E1` border).
- **30% Structural Chrome:** `#0F172A` (Top Brand Header) / `#1E293B` (Side Navigation Rail — mirrors Right in Arabic RTL!).
- **10% Focused Primary Accent:** `#0F766E` (Executive Teal) **OR** `#185C37` (Wholesale/Excel Emerald) + `#0284C7` (Info/Bank action).

### 3 Ready Corporate Access Palettes (WCAG 2.2 AA Verified!)
| Theme Preset | Canvas / Card | Header / Rail | Primary CTA | Accent Text Contrast |
| :--- | :--- | :--- | :--- | :--- |
| **Executive Slate & Teal** | `#F8FAFC` / `#FFFFFF` | `#0F172A` / `#1E293B` | `#0F766E` (white text) | **`5.4:1` AA PASS** |
| **Wholesale Emerald** | `#F8FAFC` / `#FFFFFF` | `#0F172A` / `#14532D` | `#185C37` (white text) | **`8.1:1` AAA PASS** |
| **Finance Classic Navy** | `#F4F6F9` / `#FFFFFF` | `#1B2A4A` / `#243B55` | `#1D4ED8` (white text) | **`6.7:1` AA PASS** |

*(Access accepts **`RGB(r, g, b)`** or OLE long integers in VBA — note **`#0F172A` = `RGB(15, 23, 42)`**, NEVER paste reversed hex directly into VBA `&H...` because OLE color uses **`BGR` byte order**!)*

## 2. Semantic Status Pills (Always Pair Color + Text — Colorblind Safe!)
| Business State | Fill Hex (`RGB`) | Text Hex (`RGB`) | Contrast | Required Label Text |
| :--- | :--- | :--- | :--- | :--- |
| **OK / MATCHED / PAID** | `#ECFDF5` `(236,253,245)` | `#047857` `(4,120,87)` | `5.3:1` | `OK` / `PAID` / `متوفر` |
| **WARNING / LOW / DISPUTE** | `#FFFBEB` `(255,251,235)` | `#B45309` `(180,83,9)` | `4.8:1` | `LOW` / `REVIEW` / `قريب النفاذ` |
| **DANGER / SHORTAGE / OVERDUE** | `#FEF2F2` `(254,242,242)` | `#B91C1C` `(185,28,28)` | `6.1:1` | `OVERDUE` / `SHORT` / `إعادة طلب` |
| **INFO / DRAFT / PENDING** | `#F0F9FF` `(240,249,255)` | `#0369A1` `(3,105,161)` | `5.6:1` | `DRAFT` / `PENDING` / `مسودة` |
| **INACTIVE / VOID** | `#F1F5F9` `(241,245,249)` | `#475569` `(71,85,105)` | `6.8:1` | `VOID` / `CLOSED` / `ملغى` |

## 3. Killing "Windows 95" Look: Flat Control Property Matrix
Set these properties once on a template form and copy controls everywhere (eliminates sunken gray bevels!):

| Control | Key Access Property Sheet Settings |
| :--- | :--- |
| **Command Button** | `UseTheme = No` · `Shape = Flat` · `BackColor = RGB(24,92,55)` · `HoverColor = RGB(20,83,45)` · `PressedColor = RGB(5,46,22)` · `ForeColor = White` · `BorderStyle = Transparent` · `HandCursorOnHover = Yes` |
| **Input TextBox / ComboBox** | `SpecialEffect = Flat` · `BackStyle = Normal` · `BackColor = #FFFFFF` · `BorderStyle = Solid` · `BorderColor = #CBD5E1` · `BorderWidth = Hairline` · `Top/Bottom Padding = 0.05 cm` |
| **Locked Display Field** | `BackColor = #F1F5F9` · `Locked = Yes` · `TabStop = No` · `BorderColor = #E2E8F0` |
| **KPI Hero Card (Rectangle)** | `BackColor = #FFFFFF` · `BorderColor = #E2E8F0` · top/side `0.12 cm` accent bar (`#185C37` / `#0284C7`) |
| **Continuous Datasheet Row** | `AlternateBackColor = #F8FAFC` · `GridlineStyleBottom = Solid` · `GridlineColor = #E2E8F0` · `BorderStyle = Transparent` on cells |

## 4. Accessibility & Focus Choreography
- Highlight active input on `GotFocus` (border `#0284C7`, tint `#F0F9FF`) and restore `#CBD5E1` / `#FFFFFF` on `LostFocus` so data-entry operators never lose cursor position!
- Never rely on `Red`/`Green` alone for balances — always prefix negative values with `(-)` or label (`DEBIT` / `CREDIT`).
- Keep clickable buttons **`>= 0.85 cm` tall (`~32 px`)** with generous horizontal padding and clear `ControlTipText` hints.
