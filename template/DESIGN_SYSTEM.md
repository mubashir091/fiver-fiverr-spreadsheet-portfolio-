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
- Components: `section_heading`, `kpi_card`, `add_table`, `dashboard_filter_band`, `dashboard_chart_panel`, `dashboard_insight_panel`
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


## Professional data-visualization dashboard standard

Use this standard for CRM dashboards and client data-visualization work where the data and business question justify it. The supplied Fiverr gig screenshots are the user's primary visual benchmark: training/education, hospital management and property dashboards demonstrate industry-specific KPI cards, trend and comparison charts, filters, tables and contextual information. Treat them as direction, not as layouts to copy.

### Dashboard composition
1. **Context header:** concise title, business/workspace context and reporting period.
2. **Filter band:** visible, consistently placed dropdown controls (for example date period, owner/team, source and stage). A dropdown is not a working filter until formulas, pivot connections or another supported mechanism use its selected value.
3. **KPI row:** a small set of high-value measures with clear labels, correct units, appropriate number formats and optional comparison against a meaningful prior period.
4. **Analysis panels:** a balanced grid of non-duplicative charts. Choose chart type by question: line for trends, bars for category/rank comparisons, stacked bars for composition over time, and tables for detailed comparisons. Use maps only when geographic analysis adds value.
5. **Insight/action area:** concise observations, exceptions or next actions only when supported by calculated data; never invent narrative insights.
6. **Navigation and print:** clear worksheet navigation, readable screen layout and deliberate landscape/print settings where appropriate.

### Quality rules
- Prioritize readability over dashboard density; avoid tiny labels and crowded chart grids.
- Use circular gauges/donut charts sparingly and only when they communicate a useful proportion or progress measure.
- Do not duplicate the same metric in multiple charts without a reason.
- Keep units, periods, filters and chart titles explicit.
- Use a consistent restrained palette; reserve semantic colors for status and exceptions.
- Keep detailed supporting tables available without overwhelming the overview.
- Make every KPI/chart traceable to source records and documented calculation rules.
- Test filters against multiple selections and confirm that all connected KPIs, charts and tables update consistently.
- Check empty datasets, missing dates, inactive options, large record counts and unusual values.
- Verify actual Excel workbook appearance, chart readability, formula behavior and print/PDF output. WPS remains a separate secondary compatibility check.
- Client-provided brand, examples, workflows and layout requirements override the portfolio defaults.

### Added shared dashboard components
- `dashboard_filter_band`: creates labeled Excel dropdown controls and returns their cell references. It does not itself filter data; project logic must consume the returned cells.
- `dashboard_chart_panel`: creates a titled chart area and returns a chart anchor. The project must insert a real chart backed by correct source data.
- `dashboard_insight_panel`: creates a labeled insight/action area. Populate only with evidence-backed observations or actions.

These are reusable presentation scaffolds, not a substitute for project-specific calculations, data connections, chart creation, filter wiring or workbook validation.


## Structured reusable worksheet templates

The shared template-family extensions live in `template/workbook_templates.py` and build on the design-system tokens/helpers.

### Data-entry/database template
- Builds a filterable Excel Table with a configurable number of prepared rows.
- Separates editable input columns, calculated columns and neutral/system columns.
- Marks required fields without changing the underlying table-header names.
- Provides an input/calculated/required legend, frozen header row, useful column widths and landscape print setup.
- Does not invent formulas, IDs, validation rules or sheet protection. The project builder supplies those.

### Report template
- Provides a structured executive-summary row with KPI cards and explicit number formats.
- Supports named report sections, explanatory notes and optional structured detail tables.
- Uses print-oriented layout, repeatable headings and a defined print area.
- Metric formulas and report calculations remain project-owned and must be tested against source records.

### Guided form template
- Supports grouped fields, required/optional cues, field help text and prefilled defaults.
- Supports explicit dropdown, required-text, date, whole-number and decimal validations.
- Keeps input cells visually distinct and unlocked for deliberate downstream protection rules.
- Required markers are a visual cue; project-specific save/submit logic must still enforce completeness.

### Integration and review rules
- These helpers are additive and preserve the earlier `design_system.py` API.
- Test each family with generated workbooks, save/reload checks and actual PDF inspection.
- Apply only the families a worksheet needs; do not force forms or report tables into every sheet.
- Use the shared system across all projects, including future Excel/Google Sheets and Power BI dashboard work, while adapting to each platform and client brief.
- Every dashboard needed in any project should meet the portfolio's professional data-visualization benchmark: decision-focused KPIs, meaningful charts, readable composition, genuine filters/interactions where appropriate, comparison/context tables, and evidence-based insights. The user's supplied Fiverr examples are the primary visual reference; create original layouts and improve readability rather than copying.
