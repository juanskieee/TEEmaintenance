<%@ Page Title="Log in" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="Login.aspx.vb" Inherits="eMaintenanceSystem.Login" Async="true" %>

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
    <asp:Login ID="LoginUser" runat="server" EnableViewState="true" RenderOuterTable="false" OnAuthenticate="LogIn">
        <LayoutTemplate>
            <div class="account-form">
                <section id="loginForm" class="panel panel-default">
                    <div class="panel-body">
                        <div class="text-center">
                            <h2>Log in</h2>
                            <p class="text-muted">Use your local account to access TE Maintenance.</p>
                        </div>
                        <hr />
                        <asp:PlaceHolder runat="server" ID="ErrorMessage" Visible="True">
                            <p class="text-danger" role="alert"><asp:Literal runat="server" ID="FailureText" /></p>
                        </asp:PlaceHolder>
                        <div class="form-group">
                            <asp:Label runat="server" AssociatedControlID="UserName">Employee number</asp:Label>
                            <asp:TextBox runat="server" ID="UserName" CssClass="form-control" autocomplete="username" />
                            <asp:RequiredFieldValidator runat="server" ControlToValidate="UserName"
                                CssClass="text-danger" ErrorMessage="The UserName field is required." />
                        </div>
                        <div class="form-group">
                            <asp:Label runat="server" AssociatedControlID="Password">Password</asp:Label>
                            <asp:TextBox runat="server" ID="Password" TextMode="Password" CssClass="form-control" autocomplete="current-password" />
                            <asp:RequiredFieldValidator runat="server" ControlToValidate="Password"
                                CssClass="text-danger" ErrorMessage="The password field is required." />
                        </div>
                        <div class="checkbox">
                            <asp:CheckBox runat="server" ID="RememberMe" Text="Remember me" />
                        </div>
                        <asp:Button runat="server" Text="Log in" CommandName="LogIn" CssClass="btn btn-primary btn-block" />
                        <p class="text-center account-footer">
                            <asp:HyperLink runat="server" ID="RegisterHyperLink" ViewStateMode="Disabled" NavigateUrl="~/Process/Account/Register">Register as a new user</asp:HyperLink>
                        </p>
                    </div>
                </section>
            </div>
        </LayoutTemplate>
    </asp:Login>
</asp:Content>
