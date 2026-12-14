Imports System
Imports System.Web
Imports Microsoft.AspNet.Identity
Imports Microsoft.AspNet.Identity.EntityFramework
Imports Microsoft.AspNet.Identity.Owin
Imports Owin

Partial Public Class ForgotPassword
    Inherits System.Web.UI.Page

    Protected Property StatusMessage() As String

    Protected Sub Forgot(sender As Object, e As EventArgs)
        If IsValid Then
            ' Validate the user's email address
            Dim manager = Context.GetOwinContext().GetUserManager(Of ApplicationUserManager)()
            Dim user As ApplicationUser = manager.FindByName(Email.Text)
            If user Is Nothing OrElse Not manager.IsEmailConfirmed(user.Id) Then
                FailureText.Text = "The user either does not exist or is not confirmed."
                ErrorMessage.Visible = True
                Return
            End If
            ' Email delivery and confirmation remain disabled until configured.
            loginForm.Visible = False
            DisplayEmail.Visible = True
        End If
    End Sub
End Class