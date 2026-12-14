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
        <div style="text-align: left">
            <table>
                <tr><td>&nbsp;</td><td>&nbsp;</td><td colspan="3"><strong>MTTR</strong></td><td>&nbsp;</td><td colspan="3"><strong>WAITING TIME</strong></td><td>&nbsp;</td><td colspan="3"><strong>LONG BM</strong></td><td>&nbsp;</td><td colspan="3"><strong>RE-OCCURRING</strong></td><td>&nbsp;</td><td colspan="3"><strong>QUALITY</strong></td><td>&nbsp;</td><td colspan="3"><strong>CHANGE PARTS</strong></td><td>&nbsp;</td><td colspan="3"><strong>QUANTITY</strong></td><td>&nbsp;</td><td colspan="3"><strong>AKAPEN</strong></td><td>&nbsp;</td><td colspan="3"><strong>4M</strong></td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                <tr><td>&nbsp;</td><td>&nbsp;</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>Target</td><td>&nbsp;</td><td>Action</td><td>&nbsp</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>2017</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M0" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M0" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>2018</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M1" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M1" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>2019</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M2" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M2" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>APR</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M3" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M3" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>MAY</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M4" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M4" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>JUN</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M5" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M5" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>JUL</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M6" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M6" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>AUG</strong></td>
                    <td style="height: 36px"><strong></strong></td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M7" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M7" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>SEP</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M8" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M8" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>OCT</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M9" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M9" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>NOV</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M10" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M10" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>DEC</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M11" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M11" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>JAN</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M12" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M12" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>FEB</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M13" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M13" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr>
                    <td style="width:100px; height: 36px;"><strong>MAR</strong></td>
                    <td style="height: 36px">&nbsp;</td>
                    <td  style="height:36px"><asp:textbox runat="server" id="TargetMTTR14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionMTTR14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetWT14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionWT14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetLBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionLBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetRBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionRBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetCP14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionCP14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetQTYBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionQTYBM14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="TargetAKAPEN14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="ActionAKAPEN14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Target4M14" style="width:50px" /></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"><asp:textbox runat="server" id="Action4M14" style="width:50px" /></td>
                
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>
                    <td style="height: 36px"></td>

                </tr>
                <tr><td colspan="41">&nbsp;</td></tr>
                <tr><td colspan="41" style="text-align:center"><asp:Button runat="server" ID="btnSaveData" Text="SAVE DATA" OnClick="btnSaveData_Click" onclientclick="return askConfirm('You are about to save this Data, do you want to continue?')"/></td></tr>
                <tr><td colspan="41">&nbsp;</td></tr>
            </table>
        </div>
    </asp:Panel>
</div>
</asp:Content>