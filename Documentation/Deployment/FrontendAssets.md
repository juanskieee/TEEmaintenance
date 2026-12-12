# Frontend asset organization

- `eMaintenanceSystem/Scripts/vendor/select2/`: Select2 JS and its i18n files. The ten process request pages load the same minified JS and CSS as before using the new paths. Keep i18n beside Select2 (its AMD language base is ./i18n/).
- `eMaintenanceSystem/Scripts/vendor/modernizr/`: Modernizr; the existing ~/bundles/modernizr virtual URL and bundle order are unchanged.
- `eMaintenanceSystem/Content/vendor/select2/`: Select2 CSS, unchanged.
- `eMaintenanceSystem/Content/common/`: Site.css and EMSStyle.css; the existing ~/Content/css style bundle retains Bootstrap followed by Site.css. EMSStyle.css remains unreferenced by the scanned active markup, but is retained as project content.
- Keep jQuery, Bootstrap, WebForms/MSAjax and fonts in their original paths: named ASP.NET ScriptResourceMapping references and Bootstrap relative font URLs may depend on these locations. No vendor versions or minified contents are changed. Do not reinstall/upgrade packages merely to reorganize assets; a future NuGet content reinstall can reintroduce old paths.
- Existing inline module scripts/styles remain in their pages because they may use server-generated ClientID values, postback behavior and markup order. Extract them separately only with tested behavior-preserving changes. Do not create empty common/modules script folders.

## Verification on Windows

After merge, sync, clean/rebuild, restart IIS Express and hard refresh. In browser DevTools Network/Console, check the new Select2 CSS/JS requests, Modernizr bundle, shared styles, jQuery, Bootstrap, WebForms and font requests for 404s/errors. Test all ten request modules, Select2 search/selection, postbacks, modals, validation, login and dashboard blinking. Check Debug and Release/local publish with optimization enabled where supported; keep deployed URLs and script order. Report failures in official chat #1. This is a path-only change, not a frontend redesign.
