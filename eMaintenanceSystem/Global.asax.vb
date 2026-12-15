Imports System.Web.Optimization
Imports System.Web.UI

Public Class Global_asax
    Inherits HttpApplication

    Sub Application_Start(sender As Object, e As EventArgs)
        ' Fires when the application is started
        RouteConfig.RegisterRoutes(RouteTable.Routes)
        BundleConfig.RegisterBundles(BundleTable.Bundles)
        ' Use a single local jQuery mapping for Web Forms validation and the master page.
        ScriptManager.ScriptResourceMapping.RemoveDefinition("jquery")
        ScriptManager.ScriptResourceMapping.AddDefinition("jquery", New ScriptResourceDefinition With {
            .Path = "~/Assets/JS/jquery-3.3.1.min.js",
            .DebugPath = "~/Assets/JS/jquery-3.3.1.js"
        })
    End Sub
    ' Preserve old bookmarked account URLs without retaining duplicate pages.
    Private Shared ReadOnly LegacyAccountPages As String() = {
        "AddPhoneNumber", "Confirm", "Forgot", "Lockout", "Login", "Manage",
        "ManageLogins", "ManagePassword", "Register", "RegisterExternalLogin",
        "ResetPassword", "ResetPasswordConfirmation", "TwoFactorAuthenticationSignIn", "VerifyPhoneNumber"
    }

    Sub Application_PostAuthenticateRequest(sender As Object, e As EventArgs)
        If Request.HttpMethod <> "GET" AndAlso Request.HttpMethod <> "HEAD" Then Return
        If Not String.Equals(Request.Url.AbsolutePath.TrimEnd("/"c), Request.ApplicationPath.TrimEnd("/"c), StringComparison.OrdinalIgnoreCase) Then Return

        Dim signedIn As Boolean = Context.User IsNot Nothing AndAlso Context.User.Identity IsNot Nothing AndAlso Context.User.Identity.IsAuthenticated
        Dim target As String = If(signedIn, "~/TEDashBoard", "~/TEHome/Default_TE")
        Response.Redirect(VirtualPathUtility.ToAbsolute(target) & Request.Url.Query, False)
        CompleteRequest()
    End Sub

    Sub Application_BeginRequest(sender As Object, e As EventArgs)
        If Request.HttpMethod <> "GET" AndAlso Request.HttpMethod <> "HEAD" Then Return

        Const legacyPrefix As String = "~/Account/"
        Dim path As String = Request.AppRelativeCurrentExecutionFilePath
        If Not path.StartsWith(legacyPrefix, StringComparison.OrdinalIgnoreCase) Then Return
        If Not String.IsNullOrEmpty(Request.PathInfo) Then Return

        Dim pageName As String = path.Substring(legacyPrefix.Length)
        If pageName.EndsWith(".aspx", StringComparison.OrdinalIgnoreCase) Then
            pageName = pageName.Substring(0, pageName.Length - 5)
        End If

        Dim target As String = Array.Find(LegacyAccountPages,
            Function(name) String.Equals(name, pageName, StringComparison.OrdinalIgnoreCase))
        If target Is Nothing Then Return

        Response.Redirect(VirtualPathUtility.ToAbsolute("~/Process/Account/" & target) & Request.Url.Query, False)
        CompleteRequest()
    End Sub

End Class