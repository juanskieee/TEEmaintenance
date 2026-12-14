<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="configTargetActionLine.aspx.vb" Inherits="eMaintenanceSystem.configTargetActionLine" %>


<%@ Register Assembly="System.Web.DataVisualization, Version=4.0.0.0, Culture=neutral, PublicKeyToken=31bf3856ad364e35" Namespace="System.Web.UI.DataVisualization.Charting" TagPrefix="asp" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>


<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">

<script type="text/javascript">

    function askConfirm(msg) {
        if (confirm(msg))
            return true;
        else {
            return false;
        }
    }

</script>

    <h2>&nbsp;<asp:Label id="userData_Position" runat="server" />Configure Target/Action Line</h2>
    <p>ADMIN SETTINGS FOR TARGET AND ACTION LINE</p>
<br/><br/>
<div>
    <asp:Panel runat="server" ID="pnlInfo">
        <div class="ems-align-left">
            <table>
                <tr><td>&nbsp;</td><td>&nbsp;</td><td colspan="3"><strong>MTTR</strong></td><td>&nbsp;</td><td colspan="3"><strong>WAITING TIME</strong></td><td>&nbsp;</td><td colspan="3"><strong>LONG BM</strong></td><td>&nbsp;</td><td colspan="3"><strong>RE-OCCURRING</strong></td><td>&nbsp;</td><td colspan="3"><strong>QUALITY</strong></td><td>&nbsp;</td><td colspan="3"><strong>CHANGE PARTS</strong></td><td>&nbsp;</td><td colspan="3"><strong>QUANTITY</strong></td><td>&nbsp;</td><td colspan="3"><strong>AKAPEN</strong></td><td>&nbsp;</td><td colspan="3"><strong>4M</strong></td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                <tr><td>&nbsp;</td><td>&nbsp;</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>2017</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M0" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M0" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>2018</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M1" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M1" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>2019</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M2" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M2" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>APR</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M3" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M3" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>MAY</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M4" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M4" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>JUN</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M5" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M5" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>JUL</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M6" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M6" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>AUG</strong></td>
                    <td class="ems-height-36"><strong></strong></td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M7" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M7" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>SEP</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M8" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M8" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>OCT</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M9" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M9" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>NOV</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M10" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M10" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>DEC</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M11" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M11" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>JAN</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M12" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M12" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>FEB</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M13" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M13" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr>
                    <td class="ems-width-100 ems-height-36"><strong>MAR</strong></td>
                    <td class="ems-height-36">&nbsp;</td>
                    <td class="ems-height-36" ><asp:textbox runat="server" id="TargetMTTR14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionMTTR14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetWT14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionWT14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetLBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionLBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetRBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionRBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetCP14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionCP14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetQTYBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionQTYBM14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="TargetAKAPEN14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="ActionAKAPEN14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Target4M14" CssClass="ems-width-50" /></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"><asp:textbox runat="server" id="Action4M14" CssClass="ems-width-50" /></td>
                
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>
                    <td class="ems-height-36"></td>

                </tr>
                <tr><td colspan="41">&nbsp;</td></tr>
                <tr><td colspan="41" class="ems-align-center"><asp:Button runat="server" ID="btnSaveData" Text="SAVE DATA" OnClick="btnSaveData_Click" onclientclick="return askConfirm('You are about to save this Data, do you want to continue?')"/></td></tr>
                <tr><td colspan="41">&nbsp;</td></tr>
            </table>
        </div>
    </asp:Panel>
</div>
</asp:Content>