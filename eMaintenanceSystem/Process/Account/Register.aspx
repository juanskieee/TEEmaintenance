<%@ Page Title="Register" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="Register.aspx.vb" Inherits="eMaintenanceSystem.Register" %>

<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<asp:Content runat="server" ID="BodyContent" ContentPlaceHolderID="MainContent">
    <style type="text/css">
        .account-form { max-width: 440px; margin: 36px auto; padding: 0 15px; }
        .account-form .panel-body { padding: 24px; }
        .account-form .form-control { max-width: none; }
        .account-form .text-danger { overflow-wrap: break-word; }
        .account-form .text-danger:empty { display: none; }
        .account-form h2 { margin: 0 0 8px; font-weight: 600; }
        .account-form .account-footer { margin: 18px 0 0; }
        @media (max-width: 480px) {
            .account-form { margin: 20px auto; }
            .account-form .panel-body { padding: 18px; }
        }
    </style>
    <div class="account-form">
        <section class="panel panel-default">
            <div class="panel-body">
                <div class="text-center">
                    <h2>Register</h2>
                    <p class="text-muted">Create a new account.</p>
                </div>
                <hr />
                <p class="text-danger" role="alert"><asp:Literal runat="server" ID="ErrorMessage" /></p>
                <asp:ValidationSummary runat="server" CssClass="text-danger" />
                <div class="form-group">
                    <asp:Label runat="server" AssociatedControlID="Email">Email</asp:Label>
                    <asp:TextBox runat="server" ID="Email" CssClass="form-control" TextMode="Email" autocomplete="email" />
                    <asp:RequiredFieldValidator runat="server" ControlToValidate="Email"
                        CssClass="text-danger" ErrorMessage="The email field is required." />
                </div>
                <div class="form-group">
                    <asp:Label runat="server" AssociatedControlID="Password">Password</asp:Label>
                    <asp:TextBox runat="server" ID="Password" TextMode="Password" CssClass="form-control" autocomplete="new-password" />
                    <asp:RequiredFieldValidator runat="server" ControlToValidate="Password"
                        CssClass="text-danger" ErrorMessage="The password field is required." />
                </div>
                <div class="form-group">
                    <asp:Label runat="server" AssociatedControlID="ConfirmPassword">Confirm password</asp:Label>
                    <asp:TextBox runat="server" ID="ConfirmPassword" TextMode="Password" CssClass="form-control" autocomplete="new-password" />
                    <asp:RequiredFieldValidator runat="server" ControlToValidate="ConfirmPassword"
                        CssClass="text-danger" Display="Dynamic" ErrorMessage="The confirm password field is required." />
                    <asp:CompareValidator runat="server" ControlToCompare="Password" ControlToValidate="ConfirmPassword"
                        CssClass="text-danger" Display="Dynamic" ErrorMessage="The password and confirmation password do not match." />
                </div>
                <asp:Button runat="server" OnClick="CreateUser_Click" Text="Register" CssClass="btn btn-primary btn-block" />
                <p class="text-center account-footer">Already registered? <a runat="server" href="~/Process/Account/Login">Log in</a></p>
            </div>
        </section>
    </div>
</asp:Content>
