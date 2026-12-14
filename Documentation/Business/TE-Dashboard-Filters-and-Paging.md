# TE dashboard filters and paging

- Quality is an independent Priority = QUALITY BM predicate, combined with the current status, process, location, dates, classification and search. Checking/unchecking does not reset the status selector.
- Existing initial role defaults and statistic shortcut scopes remain until an explicit status/classification change. Ordinary classification rules and composite status mapping are retained.
- All filter changes and page-size changes reset to page one. Pagination and refresh use the current controls; refresh and save clamp to the last valid page if results shrink.
- Entries per page: 10 (default), 50, 100. The grid reports the visible range and total, and displays a no-matching-results message for zero matches.
- Results are selected once per grid binding; paging is Web Forms in-memory paging, not SQL server-side paging. CSV downloads are not limited to the displayed page. Quality also applies to the ordinary category raw-data export, matching the existing composite export behavior.
- Grid criteria are rebuilt from server controls and preserved shortcut scope; the old client-posted SQL hidden fields are removed.

## Local regression

Test Quality checked/unchecked across process, location, date, ordinary/composite status, classification, search and page size. Verify exact BM ID search with matching and conflicting filters, no results, page links, count, page-size selection, statistic shortcuts, role defaults, BM selection/settings and raw export. No database changes required. Windows build and runtime verification remain pending.

## Detached pager layout

The empty state is centered outside the horizontally scrollable GridView, while its headers remain visible. Entries per page is in the filter row immediately after BM Classification. The separate pager below the table displays the matching-entry range on the left and First/Previous, up to five numeric page links, Next/Last on the right. GridView paging remains enabled; only its embedded pager is hidden. The bar remains visible with zero results, and navigation is disabled. Filter, query and export behavior are unchanged. Verify narrow viewport wrapping, horizontal scroll independence, empty state, and all page controls after rebuild.
