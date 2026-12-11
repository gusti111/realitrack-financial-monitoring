# RealiTrack Design System

Version: 1.0.1  
Product: Budget & Activity Realization Monitoring  
Audience: finance operators, activity coordinators, reviewers, and portfolio reviewers.

## Visual direction

RealiTrack uses a calm, data-first administrative interface. The visual identity combines a deep navy navigation rail, a neutral work surface, restrained blue actions, and semantic green, amber, and red states. The interface should feel dependable and practical rather than decorative. Charts and color accents support interpretation; they do not replace labels or values.

## Foundations

### Color roles

| Token | Light | Dark | Use |
|---|---|---|---|
| Canvas | `#F5F7FB` | `#101827` | Page background |
| Surface | `#FFFFFF` | `#182337` | Cards, forms, tables |
| Surface subtle | `#F8F9FC` | `#1C2A40` | Table headers and secondary surfaces |
| Text primary | `#202B40` | `#EDF2FC` | Main text and totals |
| Text secondary | `#647188` | `#B0BDD0` | Supporting content |
| Border | `#E7EBF2` | `#2A3850` | Dividers and field borders |
| Brand navy | `#13213C` | `#0D1729` | Sidebar and brand areas |
| Primary blue | `#3569E8` | `#80A0FF` | Main actions and focus |
| Success | `#14966E` | `#6BD6AD` | Completed or positive state |
| Warning | `#C88922` | `#F1C16C` | Draft or attention state |
| Danger | `#CA515B` | `#FF9AA2` | Destructive actions and over-budget state |

Use semantic tokens rather than hard-coded colors for new components. Check color contrast for every new foreground/background pairing before release.

### Typography

- Display and prominent headings: Manrope, 700–800.
- Interface and body text: DM Sans, 400–700.
- Target body copy: 14–16 px where space permits.
- Dense table content: 12–13 px minimum, with clear row spacing.
- Metadata should remain secondary but readable; do not reduce text to decorative micro-labels.

### Spacing, shape, and elevation

- Use a 4 px base spacing unit; prefer 8, 12, 16, 24, and 32 px for repeated layout gaps.
- Cards: 10–14 px radius; inputs and buttons: 7–9 px radius.
- Use subtle borders and restrained shadows. Avoid stacking shadows on nested cards.
- Keep chart, card, and table columns aligned to a consistent content grid.

### Responsive behavior

- Wide desktop: fixed sidebar with a flexible content area.
- Tablet: collapse the sidebar behind an accessible menu and scrim.
- Mobile: stack dashboard panels, keep action buttons reachable, and allow wide data tables to scroll horizontally inside their own region.
- Preserve a minimum viewport width of 320 px without page-level horizontal overflow.

## Components and interaction

### Navigation

- Group navigation by task: workspace, monitoring, reporting, and system settings.
- Show the selected page with more than color alone (background and inset indicator).
- Use `aria-current="page"` for the active destination.

### Actions

- Primary: one clear action per page section, such as adding an activity or exporting a report.
- Secondary: supporting actions such as backup, import, or theme changes.
- Destructive: visually distinct and paired with explicit confirmation before data removal.
- Icon-only actions require accessible names.

### Data tables

- Right-align currency and numeric values where practical.
- Keep headings visible and use horizontal scrolling only within the table region.
- Keep action controls separate from row text and give icon actions accessible labels.
- Empty states explain the next useful action rather than presenting a blank panel.

### Forms and dialogs

- Use visible labels, clear required markers, and inline validation messages.
- Show calculation previews when the user is entering budget components.
- Dialogs close with Escape and expose a labelled dialog role. A production version should also add focus trapping and focus restoration.

### Charts and status

- Include a text summary or accessible label for every chart.
- Use labels and values alongside colors; never make color the only carrier of meaning.
- Clearly identify all figures as simulated while using the demo workspace.

## Accessibility checklist

- Keep keyboard focus visible on buttons, inputs, selects, and scrollable table regions.
- Provide accessible names for search, icon-only actions, and navigation controls.
- Maintain readable text and test contrast against the actual theme surfaces.
- Respect `prefers-reduced-motion` for non-essential transitions.
- Test at 200% zoom and at narrow viewport widths.
- Before production, test screen-reader behavior and complete keyboard-only workflows; the current code review is not a substitute for assistive-technology testing.

## Data integrity and trust

- Distinguish planned budget, financial realization, and physical progress.
- Keep simulated values visibly marked as demo data.
- Do not imply authentication, role permissions, server audit logs, or multi-device synchronization while the app remains local-first.
- Validate every imported JSON backup before accepting it.
- Treat financial formulas as provisional until approved by the intended organization.


## Interaction and layout refinement (2026-12)

The current UI keeps the established navy/blue administrative identity and focuses on reducing friction rather than introducing new workflows.

- Navigation uses a visible active state, larger click targets, and a keyboard skip link to the main content.
- Decorative controls without a working destination (the placeholder help action and empty notification action) are omitted.
- Dashboard metrics, panels, and tables use consistent spacing, readable numeric emphasis, and restrained elevation.
- Forms use clearer labels, larger controls, and a stable action area in longer dialogs.
- Mobile layouts prioritize the current page title, compact activity selection, two-column metrics, and one-column forms.
- Motion remains subtle and respects `prefers-reduced-motion`.
- Existing data entry fields, calculations, local storage behavior, and reporting workflows are unchanged.
