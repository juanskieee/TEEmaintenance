# CSS migration — phased plan

## Phase 1: AJAX fix and CSS foundation

- Fix duplicate explicit AjaxControlToolkit behavior IDs in TE lot sample and legacy treatment fields. Map the five pairs of lot-sample numeric extenders to their own input rows. Correct treatment rows 2/3 to their own hidden legacy fields; give the remaining duplicate treatment extender its own behavior ID. Preserve server IDs and filter types.
- Load Tokens.css after the existing Bootstrap/Site bundle, then page-specific styles in a master-page head placeholder. Do not pass CSS custom properties through the legacy ASP.NET CSS minifier.
- Move all seven embedded style blocks from the six compiled pages into five page stylesheets. Reports share identical loading rules. Keep CSS order within each page and legacy selector names; tokenize matching typography and color values without changing their visual values. Move safe static dashboard/home layout declarations and master navigation styling into CSS. Existing vendor files remain untouched.
- Keep backups and uncompiled root copies unchanged; they are not deployed project content. Keep dynamic styles, Web Forms server control presentation properties, chart/series properties and inline styles that may be overridden by JavaScript until individually reviewed.

## Files

- Assets/CSS/Tokens.css — font family/size/weight, colors, backgrounds, borders, radii, spacing, shadows; base typography.
- Assets/CSS/pages/te-request.css
- Assets/CSS/pages/te-dashboard.css
- Assets/CSS/pages/pm-dashboard.css
- Assets/CSS/pages/te-home.css
- Assets/CSS/pages/reports.css

## Remaining phases

2. Finish dashboard, home, master and SkillMap literal styles and static Web Forms presentation attributes; validate control visibility and status colors. Review dynamic VB/JS styling and retain necessary runtime updates through CSS class changes where practical.
3. TE request page: migrate static inline styles and presentation attributes by functional tab, retain dynamic state and AjaxControlToolkit behavior, regression-test all role workflows, validators and evidence.
4. Common configuration and reporting pages: migrate remaining inline/embedded presentation; distinguish browser CSS from ASP.NET chart properties, which are server-rendered image settings. Consolidate proven identical rules into shared component/utilities styles only after visual testing. Remove unused first-party CSS only after reference verification.

## Verification

Retest BM 163524 and all lot-sample rows, verify console no longer reports duplicate behavior IDs, inspect work details, and collect a full stack trace if ArgumentOutOfRangeException recurs. ThreadAbortException can be expected when Response.Redirect/End terminates a request; do not suppress exceptions globally. Clean/rebuild, verify external CSS loads with HTTP 200, test dashboard, home, reports, and request layout. No DB changes. Windows build/IIS runtime and visual regression pending.
