# CSS migration — phased plan

## Phase 1: AJAX fix and CSS foundation

- Fix duplicate explicit AjaxControlToolkit behavior IDs in TE lot sample and legacy treatment fields. Map the five pairs of lot-sample numeric extenders to their own input rows. Correct treatment rows 2/3 to their own hidden legacy fields; give the remaining duplicate treatment extender its own behavior ID. Preserve server IDs and filter types.
- Load Tokens.css after the existing Bootstrap/Site bundle, then page-specific styles in a master-page head placeholder. Do not pass CSS custom properties through the legacy ASP.NET CSS minifier.
- Move all seven embedded style blocks from the six compiled pages into five page stylesheets. Reports share identical loading rules. Keep CSS order within each page and legacy selector names; tokenize matching typography and color values without changing their visual values. Move safe static dashboard/home layout declarations and master navigation styling into CSS. Existing vendor files remain untouched.
- Keep backups and uncompiled root copies unchanged; they are not deployed project content. Keep dynamic styles, Web Forms server control presentation properties, chart/series properties and inline styles that may be overridden by JavaScript until individually reviewed.

## Files

- Assets/CSS/Components.css — shared UI and Web Forms presentation classes (Phase 2).
- Assets/CSS/Tokens.css — font family/size/weight, colors, backgrounds, borders, radii, spacing, shadows; base typography.
- Assets/CSS/pages/te-request.css
- Assets/CSS/pages/te-dashboard.css
- Assets/CSS/pages/pm-dashboard.css
- Assets/CSS/pages/te-home.css
- Assets/CSS/pages/reports.css

## Phase 2: Dashboard and shared UI

- Migrate remaining live literal style attributes and static Web Forms presentation properties on TE dashboard, PM dashboard, compiled TE home, Site.Master and SkillMap to shared `Assets/CSS/Components.css`. Preserve existing page stylesheet order and server IDs, events, validation, postbacks, visibility, grid data and column settings.
- Shared classes cover dimensions, control contrast, typography, borders, alignment, wrapping, grid row presentation and initially hidden AJAX target controls. Add legacy font and selected-row tokens to preserve existing values. Components.css is directly loaded after Tokens.css and included as project content.
- Preserve native table border and SkillMap CellPadding/CellSpacing for Web Forms table-rendering compatibility, plus Panel ScrollBars, runtime row/cell status colors, JavaScript blinking and chart/validator behavior. Uncompiled root home and backups remain unchanged. OpenAuthProviders.ascx already contains no inline presentation.
- Verify TE/PM filters, search, 10/50/100 entries, paging, empty state, exports, modal triggers, home refresh, navigation and all four SkillMap level colors in IIS. Build and browser checks remain pending.

## Phase 3: TE request and stylesheet URL resolution

- Migrate 1206 active static style and Web Forms presentation attributes across all 14 functional tabs and surrounding request controls. Reuse shared classes and add request-specific declarations at the end of te-request.css. Preserve inline role/state updates, five legacy hidden/collapsed rows and AjaxControlToolkit control IDs and bindings. Consolidate repeated ItemStyle declarations in the three affected TSC fields without changing column width, wrapping or alignment.
- Explicitly resolve first-party stylesheet HtmlLink URLs to application-absolute paths in Site.Master.vb, including nested pages and FriendlyUrls. This addresses the reported te-dashboard.css 404 when caused by relative URL resolution; the physical file and VB project content entries already exist. If 404 persists, capture the complete Network Request URL and IIS status/substatus and verify the deployed file exists.
- No database, export, report template or request code-behind changes. Build and visual/role regression checks remain pending.

## Phase 4: Configuration, reporting and final stylesheet resolution

- Migrate 942 browser presentation attributes from configuration and both report pages to shared Components.css classes. Preserve all 49 active ASP.NET Chart controls and their complete definitions byte-for-byte; chart sizes, series, axes, colors and image generation are server-rendered, not browser CSS. Preserve runtime loading-overlay positioning, controls, events, validators and export logic.
- The latest main push uses explicit ResolveUrl in TE dashboard and TE home; keep both changes and the project subtype metadata. Apply the same server-evaluated URL pattern to remaining page stylesheet links, Select2 CSS and master Tokens/Components links (inside a server placeholder). Remove the superseded master control-tree resolver; literal links may not appear as HtmlLink controls. Keep stylesheet order and direct loading, not legacy CSS minification. Resolve report loading images similarly.
- All four migration phases implemented. Five legacy TE request inline row visibility styles, native Web Forms rendering settings, server-rendered charts, dynamic runtime state, vendor CSS and uncompiled backups remain intentional exceptions. Account pages were audited and contain no active targeted static presentation attributes. Leave unused/legacy stylesheet cleanup pending visual/reference verification; do not remove CSS based only on selector text.
- Reported IIS Express and JavaScript debug adapter exit code 0xFFFFFFFF does not establish an application crash or causal relationship with CSS 404s. Restart and run without debugger to isolate; if unexpected termination recurs, collect debugger log and Windows Application event details. No global exception suppression or IIS config changes.

## Verification

Retest BM 163524 and all lot-sample rows, verify console no longer reports duplicate behavior IDs, inspect work details, and collect a full stack trace if ArgumentOutOfRangeException recurs. ThreadAbortException can be expected when Response.Redirect/End terminates a request; do not suppress exceptions globally. Clean/rebuild, verify external CSS loads with HTTP 200, test dashboard, home, reports, and request layout. No DB changes. Windows build/IIS runtime and visual regression pending.
