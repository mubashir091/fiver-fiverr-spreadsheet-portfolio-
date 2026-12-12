# Portfolio Excel Design System

## Purpose
A reusable, Excel-first visual layer for all portfolio workbook generators. It standardizes visual hierarchy and interaction cues while leaving each project's formulas, data model, charts, validations and workflow under project-specific control.

## Four design families

### 1. Dashboard
Use for decision-support workbooks. Standard pattern: title/context, optional filter band, KPI cards, a small set of non-duplicative charts, and an insight/action area. Add filters and charts only when they answer a real user question.

### 2. Database and data entry
Use for structured records and operational input. Standard pattern: title/instructions, clear editable-input styling, calculated-field styling, validated fields, Excel tables, frozen headers, filters and meaningful status indicators. Colour is a cue, not a substitute for labels or protection.

### 3. Reports and documents
Use for printable or shareable outputs. Standard pattern: report title and period, concise executive summary, clearly labelled sections, readable tables, notes, totals and deliberate print settings. Check PDF pagination and scaling.

### 4. Forms, planners and workflows
Use for guided entry and process tracking. Standard pattern: clear instructions, grouped fields, required/optional distinction, task/status cues, dates and owners where relevant, and a simple next-action flow. Avoid decorative complexity.

Workbook navigation and beginner-friendly instructions are shared features across all four families, not a fifth family.

## Shared visual tokens
- Navy: primary titles and hierarchy.
- Blue: table headers and data structure.
- Teal: dashboard and section accents.
- Pale blue: calculated/KPI surfaces.
- Warm pale yellow: editable input cue.
- Green, amber and red: semantic status only.
- Aptos/Aptos Display typography; consistent spacing and row heights.

## Shared Python API
Import from `template/design_system.py`:
- Headers: `title_block`, `dashboard_header`, `data_entry_header`, `report_header`, `form_header`
- Layout scaffolds: `dashboard_layout`, `data_entry_layout`, `report_layout`, `form_layout`
- Styling: `style_title`, `style_subtitle`, `style_header`, `style_table_header`, `style_section`
- Cell meaning: `style_input_cell`, `style_formula_cell`, `style_note`, `style_status`
- Components: `section_heading`, `kpi_card`, `add_table`
- Sheet/workbook defaults: `setup_sheet`, `apply_workbook_theme`
- Tokens: `PALETTE`, `CHART_SERIES`

## Safe-use rules
- Styling must not alter source data, IDs, formulas, validations, conditional formatting, chart definitions or business logic.
- Input styling does not unlock cells; protection is a separate, deliberate workbook decision.
- Preserve existing freeze panes unless a project deliberately changes them.
- Do not add charts, dashboards, slicers or automation where they do not add value.
- Respect client-provided branding, templates, layout and instructions over portfolio defaults.
- Never rely on colour alone to communicate input, formula or status meaning.
- Keep Excel as the primary compatibility target; verify WPS separately when relevant.
- Inspect actual workbook output and exported PDF; code-level tests alone are insufficient.

## Release checklist
- [ ] Titles, subtitles, sections and navigation are consistent.
- [ ] Inputs and calculated cells are distinguishable and explained.
- [ ] KPI formulas and number formats are correct.
- [ ] Charts answer distinct business questions.
- [ ] Tables have unique headers, useful filters and suitable frozen panes.
- [ ] Status cues are labelled and accessible without colour.
- [ ] Instructions explain normal use and safe customization.
- [ ] Formulas, validations, tables and charts remain present after styling.
- [ ] Workbook opens without repair warnings.
- [ ] PDF output has no clipped columns, tiny text or split headings.
- [ ] Excel is the primary test target; WPS is tested separately where available.

## Integration policy
Every new project must use this shared toolkit rather than inventing a new palette or duplicating common helpers. Project-specific components may extend it while retaining the shared tokens and safety rules.
