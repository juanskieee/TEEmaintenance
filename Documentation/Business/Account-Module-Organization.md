# Account module organization

The existing Account Web Forms module lives at `eMaintenanceSystem/Process/Account`. The original singular folder name, page filenames, partial class names, generated designers and folder-level authorization rules are retained.

- Forms Authentication and OWIN login paths, navigation, BM submission/login redirects, account links and identity-generated email callback URLs point to the new location.
- Old GET/HEAD account-page URLs redirect to the corresponding new page, preserving the query string; old POST requests are intentionally not replayed. Unknown paths are not redirected.
- The active employee login still uses the existing `validate` stored procedure, Forms Authentication ticket and TE dashboard destination. Skill-map lookups use SQL parameters and deterministic reader disposal. The PE skill query reads MCType, matching the column selected by that query.
- Legacy ASP.NET Identity pages remain available. Disabled social-login, phone/2FA UI and email-delivery scaffolding is not enabled by this cleanup. The nonexistent 2FA Error target now returns to login.
- The account Web.config moves unchanged; existing access rules are not broadened or redesigned.
- No schema, stored procedure, credential or session configuration change is required.

## Verification after merge

Clean and rebuild in Visual Studio. Open the new login route and old bookmarked login route (with a query string), test invalid credentials, inactive user, valid TE/non-TE/PE accounts, logout, unauthenticated dashboard/request redirects, BM submission and role-specific skill access. Confirm the login cookie, master page and assets work under an IIS virtual application as well as site root. Verify the existing Manage.aspx authorization rule and any configured Identity flows in development before deployment. Legacy registration/reset/2FA functionality is not newly enabled, and is not certified by static checks.
