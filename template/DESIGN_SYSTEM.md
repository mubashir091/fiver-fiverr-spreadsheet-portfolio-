# Portfolio Excel Design System

## Purpose
A reusable visual layer for all portfolio workbook generators. It creates a consistent professional identity while allowing each workbook to use the layout that best fits its job.

## Design tokens
- Navy: primary title and strong hierarchy
- Blue: table headers and data structure
- Teal: dashboard highlights and section accents
- Pale blue: KPI values and secondary surfaces
- Neutral ink/muted text: readable body content and supporting notes
- Green / amber / red: success, caution and exception states only

## Four reusable layout families
1. **Dashboard:** clear title, compact filter area, KPI cards, a small number of purposeful charts, and action/insight areas.
2. **Database & data entry:** clear input areas, table headers, alternating rows, readable widths, validation prompts, filters and frozen headings.
3. **Reports:** clear report title, date/context line, executive summary, useful tables/charts, explanatory notes and print setup.
4. **Workbook navigation & instructions:** consistent sheet names, guide hierarchy, navigation cues, legends and beginner-friendly steps.

## Shared Python API
Import from `template/design_system.py`:
- `title_block`, `style_title`, `style_subtitle`
- `style_header`, `style_table_header`, `style_section`
- `kpi_card`, `add_table`
- `setup_sheet`, `apply_workbook_theme`
- `PALETTE` design tokens

## Safe-use rules
- Styling must never alter source data, formulas, IDs, validation rules or business logic.
- Do not add charts or dashboards where they do not add value.
- Preserve existing freeze panes unless a project deliberately changes them.
- Keep Excel compatibility first; avoid unsupported functions, macros and decorative features that make the workbook harder to use.
- Respect client-provided branding, templates, layout and instructions over portfolio defaults.
- Use conditional colors semantically; do not use color as the only way to communicate status.
- Use print scaling and page margins deliberately; verify the final PDF after generation.

## Release checklist
- [ ] Titles, subtitles and section headings are consistent and readable.
- [ ] KPI cards display the correct formula/value and meaningful number formats.
- [ ] Charts answer a real business question and do not duplicate one another.
- [ ] Input and calculated fields are visually distinguishable.
- [ ] Tables have clear headers, useful filters and frozen headings.
- [ ] Conditional formatting communicates status without obscuring data.
- [ ] Instructions explain how to use and customize the workbook.
- [ ] Workbook opens without repair warnings; formulas, validations, charts and tables remain present.
- [ ] Print/PDF output has no clipped columns, tiny text or split headings.
- [ ] Excel is the primary test target; WPS is tested separately where available.

## Integration policy
Every new project must import this shared toolkit rather than inventing a new palette or duplicate formatting helpers. Project-specific components may extend it, but must use the shared design tokens and preserve the safe-use rules above.
