Imports System.Web.Optimization
Imports System.Web.Security
Imports Newtonsoft.Json.Linq

Public Class Global_asax
    Inherits HttpApplication

    Sub Application_Start(sender As Object, e As EventArgs)
        ' Fires when the application is started
        RouteConfig.RegisterRoutes(RouteTable.Routes)
        BundleConfig.RegisterBundles(BundleTable.Bundles)
    End Sub
    ' DEV is disabled unless explicitly enabled on a local development instance.
    Public Shared Function DevInspectionAllowed() As Boolean
        Return HttpContext.Current.Request.IsLocal AndAlso
            String.Equals(ConfigurationManager.AppSettings("EnableDevInspection"), "true", StringComparison.OrdinalIgnoreCase)
    End Function

    Sub Application_PostAuthenticateRequest(sender As Object, e As EventArgs)
        If Context.User Is Nothing Then Return
        Dim identity = TryCast(Context.User.Identity, FormsIdentity)
        If identity Is Nothing OrElse Not identity.IsAuthenticated Then Return
        Dim data As JObject
        Try
            data = JObject.Parse(identity.Ticket.UserData)
        Catch ex As Newtonsoft.Json.JsonException
            Return
        End Try
        If Not String.Equals(CStr(data("Position")), "DEV", StringComparison.OrdinalIgnoreCase) Then Return

        If Not DevInspectionAllowed() Then
            FormsAuthentication.SignOut()
            Response.Redirect("~/Account/Login.aspx", True)
            Return
        End If

        Dim path = Request.AppRelativeCurrentExecutionFilePath.ToLowerInvariant()
        Select Case path
            Case "~/account/login.aspx", "~/account/login", "~/tedashboard.aspx", "~/tedashboard"
                Return
            Case "~/process/te/erequest.aspx", "~/process/te/erequest"
                If Request.HttpMethod = "GET" OrElse Request.HttpMethod = "HEAD" Then Return
            Case "~/webresource.axd", "~/scriptresource.axd"
                Return
            Case Else
                Select Case System.IO.Path.GetExtension(path)
                    Case ".css", ".js", ".png", ".jpg", ".jpeg", ".gif", ".ico", ".svg", ".woff", ".woff2", ".ttf", ".eot"
                        If Request.HttpMethod = "GET" OrElse Request.HttpMethod = "HEAD" Then Return
                End Select
        End Select
        Throw New HttpException(403, "DEV inspection is read-only and limited to TE requests.")
    End Sub
End Class