<%@ Page Title="" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="SkillMap.aspx.vb" Inherits="eMaintenanceSystem.SkillMap" %>
<asp:Content ID="Content1" ContentPlaceHolderID="MainContent" runat="server">
    <br />
    <br />
    <br />
    <br />
    <div class="ems-align-center">
        <asp:Label ID="lblName" runat="server" CssClass="ems-weight-bold ems-font-skill ems-size-legacy-xl"></asp:Label>
    </div>
    <br />
    <div align="center" height: 100%; width: 100%;">
        <asp:GridView ID="gridSkill" runat="server" CellPadding="2" CellSpacing="2" CssClass="ems-border-style-double ems-weight-normal ems-font-skill ems-size-legacy-xl ems-height-20 ems-grid-centered ems-width-645 ems-grid">
            <HeaderStyle CssClass="ems-border-style-none ems-align-center ems-align-middle" />
            <RowStyle CssClass="ems-align-center ems-align-middle ems-bg-stripe" />
            <SelectedRowStyle CssClass="ems-bg-selected" />
        </asp:GridView>
    </div>
</asp:Content>
