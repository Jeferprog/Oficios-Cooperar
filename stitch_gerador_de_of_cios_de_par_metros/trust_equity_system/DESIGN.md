---
name: Trust & Equity System
colors:
  surface: '#f7f9fb'
  surface-dim: '#d8dadc'
  surface-bright: '#f7f9fb'
  surface-container-lowest: '#ffffff'
  surface-container-low: '#f2f4f6'
  surface-container: '#eceef0'
  surface-container-high: '#e6e8ea'
  surface-container-highest: '#e0e3e5'
  on-surface: '#191c1e'
  on-surface-variant: '#43474f'
  inverse-surface: '#2d3133'
  inverse-on-surface: '#eff1f3'
  outline: '#747780'
  outline-variant: '#c4c6d0'
  surface-tint: '#3f5f92'
  primary: '#001736'
  on-primary: '#ffffff'
  primary-container: '#002b5c'
  on-primary-container: '#7594cb'
  inverse-primary: '#aac7ff'
  secondary: '#505f76'
  on-secondary: '#ffffff'
  secondary-container: '#d0e1fb'
  on-secondary-container: '#54647a'
  tertiary: '#001c10'
  on-tertiary: '#ffffff'
  tertiary-container: '#003320'
  on-tertiary-container: '#00a874'
  error: '#ba1a1a'
  on-error: '#ffffff'
  error-container: '#ffdad6'
  on-error-container: '#93000a'
  primary-fixed: '#d6e3ff'
  primary-fixed-dim: '#aac7ff'
  on-primary-fixed: '#001b3e'
  on-primary-fixed-variant: '#264779'
  secondary-fixed: '#d3e4fe'
  secondary-fixed-dim: '#b7c8e1'
  on-secondary-fixed: '#0b1c30'
  on-secondary-fixed-variant: '#38485d'
  tertiary-fixed: '#6ffbbe'
  tertiary-fixed-dim: '#4edea3'
  on-tertiary-fixed: '#002113'
  on-tertiary-fixed-variant: '#005236'
  background: '#f7f9fb'
  on-background: '#191c1e'
  surface-variant: '#e0e3e5'
typography:
  display-lg:
    fontFamily: Inter
    fontSize: 48px
    fontWeight: '700'
    lineHeight: 56px
    letterSpacing: -0.02em
  headline-lg:
    fontFamily: Inter
    fontSize: 32px
    fontWeight: '600'
    lineHeight: 40px
    letterSpacing: -0.01em
  headline-md:
    fontFamily: Inter
    fontSize: 24px
    fontWeight: '600'
    lineHeight: 32px
  headline-sm:
    fontFamily: Inter
    fontSize: 20px
    fontWeight: '600'
    lineHeight: 28px
  body-lg:
    fontFamily: Inter
    fontSize: 18px
    fontWeight: '400'
    lineHeight: 28px
  body-md:
    fontFamily: Inter
    fontSize: 16px
    fontWeight: '400'
    lineHeight: 24px
  body-sm:
    fontFamily: Inter
    fontSize: 14px
    fontWeight: '400'
    lineHeight: 20px
  label-md:
    fontFamily: Inter
    fontSize: 12px
    fontWeight: '600'
    lineHeight: 16px
    letterSpacing: 0.05em
  headline-lg-mobile:
    fontFamily: Inter
    fontSize: 28px
    fontWeight: '600'
    lineHeight: 36px
rounded:
  sm: 0.125rem
  DEFAULT: 0.25rem
  md: 0.375rem
  lg: 0.5rem
  xl: 0.75rem
  full: 9999px
spacing:
  base: 4px
  xs: 8px
  sm: 16px
  md: 24px
  lg: 32px
  xl: 48px
  gutter: 24px
  margin-mobile: 16px
  margin-desktop: 40px
---

## Brand & Style
The design system is engineered for the high-stakes environment of credit cooperatives, where trust and operational efficiency are paramount. The brand personality is authoritative yet accessible, embodying the "cooperative" spirit through a balance of professional rigor and human-centric clarity.

The visual style follows a **Modern Corporate** aesthetic. It prioritizes a highly organized information hierarchy, utilizing ample whitespace and a structured grid to reduce cognitive load during complex financial tasks. The interface conveys stability through a logic-driven layout, avoiding unnecessary ornamentation in favor of crisp, functional elements that signify security and precision.

## Colors
The palette is anchored by a deep **Navy Blue** (Primary), symbolizing institutional strength and reliability. This is supported by a sophisticated **Slate Gray** (Secondary) for sub-text and icon states.

- **Primary (#002B5C):** Used for headers, primary actions, and brand identification.
- **Surface/Neutral (#F8FAFC):** A cool-toned off-white is used for background surfaces to prevent eye strain.
- **Success (#10B981):** A vibrant green reserved for positive financial outcomes and completed signature flows.
- **Pending (#F59E0B):** A warm yellow used strictly for items requiring attention or documents awaiting signature.
- **Functional Grays:** A range of neutrals from `#1E293B` (Text) to `#E2E8F0` (Borders) ensures high contrast and legibility.

## Typography
This design system utilizes **Inter** for all roles. Inter was selected for its exceptional legibility in data-heavy contexts and its neutral, systematic tone.

For financial tables and numerical data, use `tabular-nums` OpenType features to ensure columns of figures align vertically. "Labels" should use uppercase styling with slight letter spacing to differentiate them from body text. Use `body-sm` for secondary metadata and `body-md` as the standard for all form inputs and general reading.

## Layout & Spacing
The layout employs a **12-column fluid grid** for desktop and a **4-column grid** for mobile. A consistent 8px spacing scale is used to define all margins and padding, ensuring a rhythmic, predictable flow.

- **Desktop:** 12 columns, 24px gutters, 40px outer margins.
- **Tablet:** 8 columns, 16px gutters, 24px outer margins.
- **Mobile:** 4 columns, 16px gutters, 16px outer margins.

Complex forms should be grouped into logical sections using 32px vertical spacing between groups and 16px spacing between individual input fields. Data tables should occupy the full width of their container to maximize information density without crowding.

## Elevation & Depth
To maintain a formal and trustworthy feel, this design system uses **Tonal Layers** and **Low-Contrast Outlines** rather than aggressive shadows. 

- **Level 0 (Background):** Neutral Gray (#F8FAFC).
- **Level 1 (Cards/Surface):** Pure White (#FFFFFF) with a 1px solid border (#E2E8F0).
- **Level 2 (Modals/Popovers):** Pure White with a subtle, highly diffused 10% opacity navy shadow (0px 4px 20px) to indicate interaction depth.

Avoid heavy blurs or colorful glows. Depth should be suggested through structure and fine lines, reinforcing the "organized" and "secure" narrative.

## Shapes
The shape language is **Soft**, utilizing a 4px (0.25rem) base radius. This creates a professional look that is modern but avoids the "playfulness" of highly rounded corners.

- **Standard Elements (Buttons, Inputs, Cards):** 4px.
- **Large Containers (Sections, Modals):** 8px (`rounded-lg`).
- **Status Indicators (Tags/Pills):** Fully rounded (Pill-shaped) to distinguish them from interactive buttons.

## Components
### Buttons & Inputs
Buttons feature high-contrast backgrounds with white text for primary actions. Inputs must have clearly defined borders (#CBD5E1) and distinct focus states using a 2px Primary blue ring. Labels are always positioned above the input for maximum legibility.

### Cards & Status
Status cards use a "top-border" accent (4px thick) to denote state: Navy for general, Green for success, and Yellow for pending. This allows users to scan dashboards quickly.

### Tables
Data tables are clean with no vertical lines. Horizontal dividers should be 1px (#F1F5F9). Header rows use a light gray background and bold `label-md` typography. 

### Signature Flow Indicators
A specialized "Stepper" component tracks the flow of signatures. Completed steps are indicated by a green checkmark icon, the active step by a primary blue circle, and pending steps by a gray outline. This visual map provides immediate context for long-running formal processes.

### Data Inputs
For financial values, use right-aligned text within the input field and include the currency symbol as a fixed prefix to prevent input errors.