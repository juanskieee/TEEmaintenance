<%@ Page Title="" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="SkillMap.aspx.vb" Inherits="eMaintenanceSystem.SkillMap" %>
<asp:Content ID="Content1" ContentPlaceHolderID="MainContent" runat="server">
    <br />
    <br />
    <br />
    <br />
    <div align="center">
        <asp:Label ID="lblName" runat="server" Font-Bold="True" Font-Names="Calibri" Font-Size="X-Large"></asp:Label>
    </div>
    <br />
    <div align="center" height: 100%; width: 100%;">
        <asp:GridView ID="gridSkill" runat="server" BorderStyle="Double" CellPadding="2" CellSpacing="2" Font-Bold="False" Font-Names="Calibri" Font-Size="X-Large" Height="20px" HorizontalAlign="Center" Width="645px">
            <HeaderStyle BorderStyle="None" HorizontalAlign="Center" VerticalAlign="Middle" />
            <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" BackColor="#E9E9E9" />
            <SelectedRowStyle BackColor="#66FFFF" />
        </asp:GridView>
    </div>
</asp:Content>
