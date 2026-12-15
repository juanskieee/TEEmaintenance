<%@ Page Title="Log in" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="Login.aspx.vb" Inherits="eMaintenanceSystem.Login" Async="true" %>

<asp:Content runat="server" ID="BodyContent" ContentPlaceHolderID="MainContent">
    <link rel="stylesheet" href="<%= ResolveUrl("~/Assets/CSS/Account.css") %>" />
    <div class="account-form">
        <asp:Login ID="LoginUser" runat="server" EnableViewState="true" RenderOuterTable="false" OnAuthenticate="LogIn">
            <LayoutTemplate>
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
                            <div class="account-password">
                                <asp:TextBox runat="server" ID="Password" TextMode="Password" CssClass="form-control" autocomplete="current-password" />
                                <button type="button" class="account-password-toggle" aria-label="Show password" aria-pressed="false" title="Show password">
                                    <span class="glyphicon glyphicon-eye-close" aria-hidden="true"></span>
                                </button>
                            </div>
                            <asp:RequiredFieldValidator runat="server" ControlToValidate="Password"
                                CssClass="text-danger" ErrorMessage="The password field is required." />
                        </div>
                        <div class="account-remember">
                            <asp:CheckBox runat="server" ID="RememberMe" Text="Remember me" />
                        </div>
                        <asp:Button runat="server" Text="Log in" CommandName="LogIn" CssClass="btn btn-primary btn-block" />
                        <p class="text-center account-footer">
                            <asp:HyperLink runat="server" ID="RegisterHyperLink" ViewStateMode="Disabled" NavigateUrl="~/Process/Account/Register">Register as a new user</asp:HyperLink>
                        </p>
                    </div>
                </section>
            </LayoutTemplate>
        </asp:Login>
    </div>
    <script src="<%= ResolveUrl("~/Assets/JS/Account.js") %>"></script>
</asp:Content>
