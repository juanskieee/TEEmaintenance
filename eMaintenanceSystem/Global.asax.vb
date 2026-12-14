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
End Class