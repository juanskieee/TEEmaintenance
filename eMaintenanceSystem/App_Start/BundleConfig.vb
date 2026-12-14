Imports System.Collections.Generic
Imports System.Linq
Imports System.Web
Imports System.Web.Optimization

Public Class BundleConfig
    ' For more information on Bundling, visit https://go.microsoft.com/fwlink/?LinkID=303951
    Public Shared Sub RegisterBundles(ByVal bundles As BundleCollection)
        bundles.Add(New ScriptBundle("~/bundles/WebFormsJs").Include(
                        "~/Assets/JS/WebForms/WebForms.js",
                        "~/Assets/JS/WebForms/WebUIValidation.js",
                        "~/Assets/JS/WebForms/MenuStandards.js",
                        "~/Assets/JS/WebForms/Focus.js",
                        "~/Assets/JS/WebForms/GridView.js",
                        "~/Assets/JS/WebForms/DetailsView.js",
                        "~/Assets/JS/WebForms/TreeView.js",
                        "~/Assets/JS/WebForms/WebParts.js"))

        ' Order is very important for these files to work, they have explicit dependencies
        bundles.Add(New ScriptBundle("~/bundles/MsAjaxJs").Include(
                "~/Assets/JS/WebForms/MSAjax/MicrosoftAjax.js",
                "~/Assets/JS/WebForms/MSAjax/MicrosoftAjaxApplicationServices.js",
                "~/Assets/JS/WebForms/MSAjax/MicrosoftAjaxTimer.js",
                "~/Assets/JS/WebForms/MSAjax/MicrosoftAjaxWebForms.js"))

        ' Use the Development version of Modernizr to develop with and learn from. Then, when you’re
        ' ready for production, use the build tool at https://modernizr.com to pick only the tests you need
        bundles.Add(New ScriptBundle("~/bundles/modernizr").Include(
                        "~/Assets/JS/modernizr-*"))
    End Sub
End Class
