<%@ Page Title="eRequest" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="eRequest.aspx.vb" Inherits="eMaintenanceSystem.eRequest_TE" EnableEventValidation="false" %>

<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>

<%--Sir Migz updated Source Code 2/8/2021 Based Copy--%>

<asp:Content ID="PageStylesContent" ContentPlaceHolderID="PageStyles" runat="server">
    <link rel="stylesheet" href="<%: ResolveUrl("~/Assets/CSS/pages/te-request.css") %>" />
</asp:Content>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    <h2>&nbsp;<asp:Label ID="userData_Position" runat="server" />
        <asp:Label ID="lblPriority" runat="server" Visible="False" />
        Request</h2>
    <p>
        Your are under
        <asp:Label ID="userData_Location" runat="server" />
        <asp:Label ID="userData_Process" runat="server" />
        Process.
    </p>
    <asp:HiddenField ID="hfLocation" runat="server" />
    <table class="ems-width-100-pct">
        <tr>
            <td class="req-w-30-pct">
                <asp:Label runat="server" ID="iSpecialDevice" Visible="false" Text="[SPECIAL DEVICE]" CssClass="req-color-blue ems-weight-bold ems-size-legacy-xl" />
            </td>
            <td class="ems-align-center">
                <asp:Label ID="lblSkill" runat="server" CssClass="req-color-blue ems-weight-bold ems-size-legacy-xl" />
            </td>
        </tr>
    </table>

    <asp:ValidationSummary runat="server" ShowMessageBox="true" ShowSummary="false" />
    

    <script type="text/javascript">
        var launch = false;
        function launchModal() {
            launch = true;
        }

        function PrevPage() {
            //var tp_detailsofrequest = document.getElementById("tpDetailsOfRequest");
            //document.getElementById("TabContainer1").selectedIndex = 1;
            var cPage = $find('<%=TabContainer1.ClientID%>').get_activeTabIndex();
            if (cPage != "0") {
                $find('<%=TabContainer1.ClientID%>').set_activeTabIndex(+cPage - 1);
            }
        }

        function NextPage() {
            //var tp_detailsofrequest = document.getElementById("tpDetailsOfRequest");
            //document.getElementById("TabContainer1").selectedIndex = 1;
            var cPage = $find('<%=TabContainer1.ClientID%>').get_activeTabIndex();
            $find('<%=TabContainer1.ClientID%>').set_activeTabIndex(+cPage + 1);
        }

        function ShowFull() {
            $('#modalImage').modal('show');

        }

        function pageLoad() {
            if (launch) {
                $find("mpeGLInvalidOPReq").show();
                $find("mpePMApproveGLOPReq").show();
                $find("mpePEApprovePMTurnover").show();
                $find("mpePMConfirmPEDone").show();
                $find("mpeGLResolvedOPReq").show();
            }
        }

        function doCheck() {
            if (document.getElementById('<%=tbxTestNoNG.ClientID%>').value != "") {
                if (/[^A-Za-z\d]/.test(document.getElementById('<%=tbxTestNoNG.ClientID%>').value)) {
                    document.getElementById('<%=tbxTestNoNG.ClientID%>').value = "";
                    alert("[Details of Request] - Special Character on Test No NG is not allow");
                }
            }
        }

    <%--    function set4M_Cause() {
           if (document.getElementById('<%=ddCauseOptions.ClientID%>').value == "OTHER") {
                document.getElementById('<%=tbx4MCause1.ClientID%>').value = "OTHER";
            }
            else {
                document.getElementById('<%=tbx4MCause1.ClientID%>').value = document.getElementById('<%=ddCauseOptions.ClientID%>').value;
            }
        }

        function set4M_Prev() {
          if (document.getElementById('<%=ddPrevOptions.ClientID%>').value == "OTHERS") {
                document.getElementById('<%=tbx4MPrev1.ClientID%>').value = "OTHERS";
            }
            else {
                document.getElementById('<%=tbx4MPrev1.ClientID%>').value = document.getElementById('<%= ddPrevOptions.ClientID%>').value;
            }
        }

        function Val4M() {
            if (document.getElementById('<%=ddl4m.ClientID%>').selectedIndex == 0) {     
                var drp1 = document.getElementById('<%=ddCauseOptions.ClientID%>');
                for (i = drp1.options.length - 1; i >= 0 ;i--)
                {
                    drp1.options[i] = null;
                    console.log(i);
                }
            }
            else if (document.getElementById('<%=ddl4m.ClientID%>').selectedIndex == 1) {
                var drp1 = document.getElementById('<%=ddCauseOptions.ClientID%>');
                for (i = drp1.options.length - 1; i >= 0 ;i--)
                {
                    drp1.options[i] = null;
                    console.log(i);
                }

                drp1.options[drp1.options.length] = new Option('OP', 'OP');
                drp1.options[drp1.options.length] = new Option('TE', 'TE');
                drp1.options[drp1.options.length] = new Option('OTHER', 'OTHER');   
                document.getElementById('<%=tbx4MCause1.ClientID%>').value = "OP";
            }
            else if (document.getElementById('<%=ddl4m.ClientID%>').selectedIndex == 2) {
                var drp1 = document.getElementById('<%=ddCauseOptions.ClientID%>');
                for (i = drp1.options.length - 1; i >= 0 ;i--)
                {
                    drp1.options[i] = null;
                }

                drp1.options[drp1.options.length] = new Option('TESTER', 'TESTER');
                drp1.options[drp1.options.length] = new Option('BOX', 'BOX');
                drp1.options[drp1.options.length] = new Option('OTHER', 'OTHER'); 
                document.getElementById('<%=tbx4MCause1.ClientID%>').value = "TESTER";
            }
            else if (document.getElementById('<%=ddl4m.ClientID%>').selectedIndex == 3) {

                var drp1 = document.getElementById('<%=ddCauseOptions.ClientID%>');
                for (i = drp1.options.length - 1; i >= 0 ;i--)
                {
                    drp1.options[i] = null;
                }

                drp1.options[drp1.options.length] = new Option('FORCE', 'FORCE');
                drp1.options[drp1.options.length] = new Option('NATURAL', 'NATURAL');
                drp1.options[drp1.options.length] = new Option('ELECTRICAL', 'ELECTRICAL');   
                document.getElementById('<%=tbx4MCause1.ClientID%>').value = "FORCE";

            }
            else {

                var drp1 = document.getElementById('<%=ddCauseOptions.ClientID%>');
                for (i = drp1.options.length - 1; i >= 0 ;i--)
                {
                    drp1.options[i] = null;
                }

                drp1.options[drp1.options.length] = new Option('STANDARD', 'STANDARD');
                drp1.options[drp1.options.length] = new Option('PREVENTION', 'PREVENTION');
                drp1.options[drp1.options.length] = new Option('OTHER', 'OTHER');   
     document.getElementById('<%=tbx4MCause1.ClientID%>').value = "STANDARD";

            }
        
        }--%>

        function CheckBinCat() {
            if (document.getElementById('<%=chkbin6.ClientID%>').checked != false || document.getElementById('<%=chkbin7.ClientID%>').checked != false || document.getElementById('<%=chkbin8.ClientID%>').checked != false || document.getElementById('<%=chkbin9.ClientID%>').checked != false || document.getElementById('<%=chkbin10.ClientID%>').checked != false || document.getElementById('<%=chkbin11.ClientID%>').checked != false || document.getElementById('<%=chkbin12.ClientID%>').checked != false || document.getElementById('<%=chkbin13.ClientID%>').checked != false || document.getElementById('<%=chkbin14.ClientID%>').checked != false || document.getElementById('<%=chkbin15.ClientID%>').checked != false || document.getElementById('<%=chkbin16.ClientID%>').checked != false || document.getElementById('<%=chkbin17.ClientID%>').checked != false || document.getElementById('<%=chkbin18.ClientID%>').checked != false || document.getElementById('<%=chkbin19.ClientID%>').checked != false || document.getElementById('<%=chkbin29.ClientID%>').checked != false || document.getElementById('<%=chkbin30.ClientID%>').checked != false || document.getElementById('<%=chkbin31.ClientID%>').checked != false || document.getElementById('<%=chkbin32.ClientID%>').checked != false ) {
                document.getElementById('<%=tbxreqBinCat.ClientID%>').value = "1";
            }
            else {
                document.getElementById('<%=tbxreqBinCat.ClientID%>').value = "";
            }

        }

        function CheckDURVal() {
            if (document.getElementById('<%=chkboxDUT1.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT2.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT3.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT4.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT5.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT6.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT7.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT8.ClientID%>').checked != false || document.getElementById('<%=chkboxDUT9.ClientID%>').checked != false) {
                document.getElementById('<%=txtCT13.ClientID%>').value = "1"
            }
            else {
                document.getElementById('<%=txtCT13.ClientID%>').value = ""
            }
        }

<%--        function CheckBoxVal() {
            if (document.getElementById('<%=tbxBoxNo1.ClientID%>').value != "" || document.getElementById('<%=tbxBoxNo2.ClientID%>').value != "" || document.getElementById('<%=tbxBoxNo3.ClientID%>').value != "" || document.getElementById('<%=tbxBoxNo4.ClientID%>').value != "" || document.getElementById('<%=tbxBoxNo5.ClientID%>').value != "" || document.getElementById('<%=tbxBoxNo6.ClientID%>').value != "" || document.getElementById('<%=tbxBoxNo7.ClientID%>').value != "" || document.getElementById('<%=tbxBoxNo8.ClientID%>').value != "") {
                document.getElementById('<%=txtCT14.ClientID%>').value = "1"
            }
            else {
                document.getElementById('<%=txtCT14.ClientID%>').value = ""
            }
        }--%>

        function CNState_() {
            if (document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').value == "TEST BOARD") {
                <%--document.getElementById('tr_CN').style.display = 'none';
                document.getElementById('<%=ddlCN.ClientID%>').style.visibility = 'visible'

                document.getElementById('<%=tr_Rem.ClientID%>').style.display ='none';
                //document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').style.visibility = 'visible'
                document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').visibility = true;

                document.getElementById("tr_Con").style.display ='';
                document.getElementById('<%=ddlECondition.ClientID%>').style.visibility = 'visible'--%>
            }
            else if (document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').value == "TELEKO EVIDENCE") {
                <%--document.getElementById('<%=tr_Rem.ClientID%>').style.display ='none';
                document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').style.visibility = 'hidden'

                document.getElementById("tr_Con").style.display ='none';
                document.getElementById('<%=ddlECondition.ClientID%>').style.visibility = 'hidden'
                document.getElementById('<%=ddlECondition.ClientID%>').selectedIndex = 0;

                document.getElementById("tr_CN").style.display ='none';
                document.getElementById('<%=ddlCN.ClientID%>').style.visibility = 'hidden'
                document.getElementById('<%=ddlCN.ClientID%>').selectedIndex = 0;--%>
            }
            else if (document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').value == "REQUEST CONTENT") {
                document.getElementById("tr_CN").style.display = 'none';
                document.getElementById('<%=ddlCN.ClientID%>').style.visibility = 'hidden'
                document.getElementById('<%=ddlCN.ClientID%>').selectedIndex = 0;

                document.getElementById('<%=tr_Rem.ClientID%>').style.display = 'none';
                document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').style.visibility = 'visible'

                document.getElementById("tr_Con").style.display = '';
                document.getElementById('<%=ddlECondition.ClientID%>').style.visibility = 'visible'
            }
}

function validatePMQuality() {
    if (document.getElementById('<%=ddlQJudgement1.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement2.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement3.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement4.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement6.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement7.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement8.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement9.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement10.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement12.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxEDSCSP1quality.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlCPUtest.ClientID%>').selectedIndex != 0) {
        document.getElementById('<%=txtJudge.ClientID%>').value = "1"
    }
    else {
        document.getElementById('<%=txtJudge.ClientID%>').value = ""
    }
}

//document.getElementById('<=tbxQProd1.ClientID%>').selectedIndex != 0 && document.getElementById('<=tbxQProd6.ClientID%>').selectedIndex != 0 && document.getElementById('<=tbxQProd8.ClientID%>').selectedIndex != 0 && document.getElementById('<=tbxQProd10.ClientID%>').selectedIndex != 0 &&

function validateGLQuality(valNo) {

    if (document.getElementById('<%=tbxQProd2.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd3.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd5.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd7.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd9.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd11.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd12.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxEDSCS1Pprod.ClientID%>').selectedIndex != 0) {

                document.getElementById('<%=txtProd.ClientID%>').value = "1"
            }
            else {
                document.getElementById('<%=txtProd.ClientID%>').value = ""
            }
            <%--if (valNo == "1") {
                var iniStr1 = document.getElementById('<%=tbxQProd1.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd1.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "2") {
                var iniStr1 = document.getElementById('<%=tbxQProd2.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd2.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "3") {
                var iniStr1 = document.getElementById('<%=tbxQProd3.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd3.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "4") {
                var iniStr1 = document.getElementById('<%=tbxQProd4.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd4.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "5") {
                var iniStr1 = document.getElementById('<%=tbxQProd5.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd5.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "6") {
                var iniStr1 = document.getElementById('<%=tbxQProd6.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd6.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "7") {
                var iniStr1 = document.getElementById('<%=tbxQProd7.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd7.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "8") {
                var iniStr1 = document.getElementById('<%=tbxQProd8.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd8.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "9") {
                var iniStr1 = document.getElementById('<%=tbxQProd9.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd9.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "10") {
                var iniStr1 = document.getElementById('<%=tbxQProd10.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd10.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "11") {
                var iniStr1 = document.getElementById('<%=tbxQProd11.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd11.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
             --%>
            if (valNo == "12") {
                <%--var iniStr1 = document.getElementById('<%=tbxQProd12.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd12.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }--%>

                //document.getElementById("tbxGLJudgment").value = Me.inAccountNo;

                //var selectedValue = document.getElementById("ddGLJudgment").value;
                //Alert("TESTING:   " + selectedValue);


            }
          <%--  if (valNo == "13") {
                var iniStr1 = document.getElementById('<%=tbxQProd13.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd13.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }--%>
        }

        function ComputeTotalQty_DH(val) {
            if (val == "1") {
                var Val1 = document.getElementById('<%=tbxB1.ClientID%>').value, Val2 = document.getElementById('<%=tbxC1.ClientID%>').value;
                document.getElementById('<%=tbxD1.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxA1.ClientID%>').value = <%=inAccountNo %>;
            }
            if (val == "2") {
                var Val1 = document.getElementById('<%=tbxB2.ClientID%>').value, Val2 = document.getElementById('<%=tbxC2.ClientID%>').value;
                document.getElementById('<%=tbxD2.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxA2.ClientID%>').value = <%=inAccountNo %>;
            }
            if (val == "3") {
                var Val1 = document.getElementById('<%=tbxB3.ClientID%>').value, Val2 = document.getElementById('<%=tbxC3.ClientID%>').value;
                document.getElementById('<%=tbxD3.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxA3.ClientID%>').value = <%=inAccountNo %>;
            }
            if (val == "4") {
                var Val1 = document.getElementById('<%=tbxB4.ClientID%>').value, Val2 = document.getElementById('<%=tbxC4.ClientID%>').value;
                document.getElementById('<%=tbxD4.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxA4.ClientID%>').value = <%=inAccountNo %>;
            }
            if (val == "5") {
                var Val1 = document.getElementById('<%=tbxB5.ClientID%>').value, Val2 = document.getElementById('<%=tbxC5.ClientID%>').value;
                document.getElementById('<%=tbxD5.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxA5.ClientID%>').value = <%=inAccountNo %>;
            }
        }

        function ComputeLotSampleUse(val) {
            if (val == "1") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG1.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested1.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL1.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxLotSampleConfirmation1.ClientID%>').value = <%=inAccountNo %>;
            }
            else if (val == "2") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG2.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested2.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL2.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxLotSampleConfirmation2.ClientID%>').value = <%=inAccountNo %>;
            }
            else if (val == "3") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG3.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested3.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL3.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxLotSampleConfirmation3.ClientID%>').value = <%=inAccountNo %>;
            }
            else if (val == "4") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG4.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested4.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL4.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxLotSampleConfirmation4.ClientID%>').value = <%=inAccountNo %>;
            }
            else if (val == "5") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG5.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested5.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL5.ClientID%>').value = +Val1 + +Val2;
                document.getElementById('<%=tbxLotSampleConfirmation5.ClientID%>').value = <%=inAccountNo %>;
            }

    var Val1 = document.getElementById('<%=tbxLotSampleTTL1.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleTTL2.ClientID%>').value, Val3 = document.getElementById('<%=tbxLotSampleTTL3.ClientID%>').value, Val4 = document.getElementById('<%=tbxLotSampleTTL4.ClientID%>').value, Val5 = document.getElementById('<%=tbxLotSampleTTL5.ClientID%>').value;
            document.getElementById('<%=tbxV1.ClientID%>').value = +Val1 + +Val2 + +Val3 + +Val4 + +Val5;
        }


        function ComputeTotalQty_OP() {
            var Val1 = document.getElementById('<%=tbxFail1.ClientID%>').value, Val2 = document.getElementById('<%=tbxPass1.ClientID%>').value;
            document.getElementById('<%=tbxTTL1.ClientID%>').value = +Val1 + +Val2;
            document.getElementById('<%=tbxCheckedBy1.ClientID%>').value = <%=inAccountNo %>;
        }

        function ComputeTotalQty_OP1() {
            var Val1 = document.getElementById('<%=tbxFail2.ClientID%>').value, Val2 = document.getElementById('<%=tbxPass2.ClientID%>').value;
            document.getElementById('<%=tbxTTL2.ClientID%>').value = +Val1 + +Val2;
            document.getElementById('<%=tbxCheckedBy2.ClientID%>').value = <%=inAccountNo %>;
        }

        function ActionTaken(valNo) {
            if (valNo == "1") {
                var iniStr = document.getElementById('<%=tbxTreatment1.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment1.ClientID%>').value = "";
                }
            }
            if (valNo == "2") {
                var iniStr = document.getElementById('<%=tbxTreatment3.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment3.ClientID%>').value = "";
                }
            }
            if (valNo == "3") {
                var iniStr = document.getElementById('<%=tbxTreatment3.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment3.ClientID%>').value = "";
                }
            }
            if (valNo == "4") {
                var iniStr = document.getElementById('<%=tbxTreatment4.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment4.ClientID%>').value = "";
                }
            }
            if (valNo == "5") {
                var iniStr = document.getElementById('<%=tbxTreatment5.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment5.ClientID%>').value = "";
                }
            }
            if (valNo == "6") {
                var iniStr = document.getElementById('<%=tbxTreatment6.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment6.ClientID%>').value = "";
                }
            }
            if (valNo == "7") {
                var iniStr = document.getElementById('<%=tbxTreatment7.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment7.ClientID%>').value = "";
                }
            }
            if (valNo == "8") {
                var iniStr = document.getElementById('<%=tbxTreatment8.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment8.ClientID%>').value = "";
                }
            }
            if (valNo == "9") {
                var iniStr = document.getElementById('<%=tbxTreatment9.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment9.ClientID%>').value = "";
                }
            }
            if (valNo == "10") {
                var iniStr = document.getElementById('<%=tbxTreatment10.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length < 1) {
                    document.getElementById('<%=tbxTreatment10.ClientID%>').value = "";
                }
            }
        }

        function CheckInput_AR(val) {
            if (val == "1") {
                var iniStr1 = document.getElementById('<%=tbxSpecs1.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxARBefore1.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxARAfter1.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=txtCT9.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtCT9.ClientID%>').value = "1";
                }
            }
            if (val == "2") {
                var iniStr1 = document.getElementById('<%=tbxSpecs2.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxARBefore2.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxARAfter2.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=txtCT10.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtCT10.ClientID%>').value = "1";
                }
            }
            if (val == "3") {
                var iniStr1 = document.getElementById('<%=tbxSpecs3.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxARBefore3.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxARAfter3.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=txtCT11.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtCT11.ClientID%>').value = "1";
                }
            }
        }

        function WDVal(valNo) {
            var current_datetime = new Date();
            var acc = <%=inAccountNo%>;
            //var _Date = current_datetime.getFullYear() + "-" + (current_datetime.getMonth() + 1) + "-" + current_datetime.getDate() + " " + current_datetime.getHours() + ":" + current_datetime.getMinutes() + ":" + current_datetime.getSeconds();
            var _Date = document.getElementById('<%=tbxDateOfOccurrence.ClientID%>').value
            if (valNo == "1") {
                var iniStr = document.getElementById('<%=tbxWD1.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate1.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate1.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc1.ClientID%>').value = acc;
                    document.getElementById('<%=tbx1DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate1.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime1.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate1End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime1End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx1DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx1TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx1TimeEnd.ClientID%>').value = "";

                }
                else {
                    document.getElementById('<%=tbxWDate1.ClientID%>').value = ""
                    document.getElementById('<%=tbxWAcc1.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate1End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime1.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime1End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate1.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime1.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate1End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime1End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx1DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx1TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx1DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx1TimeEnd.ClientID%>').value = "1";

                    <%--                document.getElementById('<%=tbx1DateEnd.ClientID%>').value = "1";--%> 
                }
            }
            if (valNo == "2") {
                var iniStr = document.getElementById('<%=tbxWD2.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate2.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate2.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc2.ClientID%>').value = acc;
                    document.getElementById('<%=tbx2DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate2.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime2.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate2End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime2End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx2DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx2TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx2TimeEnd.ClientID%>').value = "";

                }
                else {
                    document.getElementById('<%=tbxWDate2.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc2.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate2End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime2.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime2End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate2.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime2.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate2End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime2End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx2DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx2TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx2DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx2TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx2DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "3") {
                var iniStr = document.getElementById('<%=tbxWD3.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate3.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate3.ClientID%>').value = _Date;  --%> 
                    document.getElementById('<%=tbxWAcc3.ClientID%>').value = acc;
                    document.getElementById('<%=tbx3DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate3.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime3.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate3End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime3End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx3DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx3TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx3TimeEnd.ClientID%>').value = "";

                }
                else {
                    document.getElementById('<%=tbxWDate3.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc3.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate3End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime3.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime3End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate3.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime3.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate3End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime3End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx3DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx3TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx3DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx3TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx3DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "4") {
                var iniStr = document.getElementById('<%=tbxWD4.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate4.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate4.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc4.ClientID%>').value = acc;
                    document.getElementById('<%=tbx4DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate4.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime4.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate4End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime4End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx4DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx4TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx4TimeEnd.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxWDate4.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc4.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate4End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime4.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime4End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate4.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime4.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate4End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime4End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx4DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx4TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx4DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx4TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx4DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "5") {
                var iniStr = document.getElementById('<%=tbxWD5.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate5.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate5.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc5.ClientID%>').value = acc;
                    document.getElementById('<%=tbx5DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate5.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime5.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate5End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime5End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx5DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx5TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx5TimeEnd.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxWDate5.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc5.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate5End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime5.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime5End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate5.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime5.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate5End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime5End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx5DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx5TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx5DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx5TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx5DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "6") {
                var iniStr = document.getElementById('<%=tbxWD6.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate6.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate6.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc6.ClientID%>').value = acc;
                    document.getElementById('<%=tbx6DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate6.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime6.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate6End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime6End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx6DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx6TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx6TimeEnd.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxWDate6.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc6.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate6End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime6.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime6End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate6.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime6.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate6End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime6End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx6DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx6TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx6DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx6TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx6DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "7") {
                var iniStr = document.getElementById('<%=tbxWD7.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate7.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate7.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc7.ClientID%>').value = acc;
                    document.getElementById('<%=tbx7DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate7.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime7.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate7End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime7End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx7DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx7TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx7TimeEnd.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxWDate7.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc7.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate7End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime7.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime7End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate7.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime7.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate7End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime7End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx7DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx7TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx7DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx7TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx7DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "8") {
                var iniStr = document.getElementById('<%=tbxWD8.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate8.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate8.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc8.ClientID%>').value = acc;
                    document.getElementById('<%=tbx8DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate8.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime8.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate8End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime8End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx8DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx8TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx8TimeEnd.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxWDate8.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc8.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate8End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime8.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime8End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate8.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime8.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate8End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime8End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx8DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx8TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx8DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx8TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx8DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "9") {
                var iniStr = document.getElementById('<%=tbxWD9.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate9.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate9.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc9.ClientID%>').value = acc;
                    document.getElementById('<%=tbx9DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate9.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime9.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate9End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime9End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx9DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx9TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx9TimeEnd.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxWDate9.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc9.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate9End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime9.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime9End.ClientID%>').value = "";
                    document.getElementById('<%=tbxWDate9.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime9.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate9End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime9End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx9DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx9TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx9DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx9TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx9DateEnd.ClientID%>').value = "1";--%>
                }
            }
            if (valNo == "10") {
                var iniStr = document.getElementById('<%=tbxWD10.ClientID%>').value;
                var nStr_hypen = iniStr.replace(/-/g, '');
                var nStr_space = nStr_hypen.replace(/ /g, '');
                if (nStr_space.length > 0) {
<%--                document.getElementById('<%=tbxWDate10.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxWDate10.ClientID%>').value = _Date;--%>
                    document.getElementById('<%=tbxWAcc10.ClientID%>').value = acc;
                    document.getElementById('<%=tbx10DateEnd.ClientID%>').value = "";

                    document.getElementById('<%=tbxWDate10.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime10.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxDate10End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbxTime10End.ClientID%>').disabled = false;
                    document.getElementById('<%=tbx10DateStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx10TimeStart.ClientID%>').value = "";
                    document.getElementById('<%=tbx10TimeEnd.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxWDate10.ClientID%>').value = "";
                    document.getElementById('<%=tbxWAcc10.ClientID%>').value = "";
                    document.getElementById('<%=tbxDate10End.ClientID%>').value = "";

                    document.getElementById('<%=tbxTime10.ClientID%>').value = ""
                    document.getElementById('<%=tbxTime10End.ClientID%>').value = ""; 
                    document.getElementById('<%=tbxWDate10.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime10.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxDate10End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbxTime10End.ClientID%>').disabled = true;
                    document.getElementById('<%=tbx10DateStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx10TimeStart.ClientID%>').value = "1";
                    document.getElementById('<%=tbx10DateEnd.ClientID%>').value = "1";
                    document.getElementById('<%=tbx10TimeEnd.ClientID%>').value = "1";

<%--                document.getElementById('<%=tbx10DateEnd.ClientID%>').value = "1";--%>
                }
            }
        }

        function getTENo(val) {
            var _AccNo = <%=inAccountNo%>;
            
            if (val == "1") {
                var iniStr1 = document.getElementById('<%=tbxCI_B1.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxCI_C1.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1) {
                    document.getElementById('<%=tbxCI_D1.ClientID%>').value = "";
                    document.getElementById('<%=txtCT1.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D1.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT1.ClientID%>').value = "1";
                }
            }
            if (val == "2") {
                var iniStr1 = document.getElementById('<%=tbxCI_B2.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxCI_C2.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1) {
                    document.getElementById('<%=tbxCI_D2.ClientID%>').value = "";
                    document.getElementById('<%=txtCT2.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D2.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT2.ClientID%>').value = "1";
                }
            }
            if (val == "3") {
                var iniStr1 = document.getElementById('<%=tbxCI_A3.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxCI_B3.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxCI_C3.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=tbxCI_D3.ClientID%>').value = "";
                    document.getElementById('<%=txtCT3.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D3.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT3.ClientID%>').value = "1";
                }
            }
            if (val == "19") {
                var iniStr1 = document.getElementById('<%=tbxCI_A19.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxCI_B19.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxCI_C19.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=tbxCI_D19.ClientID%>').value = "";
                    document.getElementById('<%=txtCT19.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D19.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT19.ClientID%>').value = "1";
                }
            }
            if (val == "4") {
                var iniStr1 = document.getElementById('<%=tbxCI_A4.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxCI_B4.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxCI_C4.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=tbxCI_D4.ClientID%>').value = "";
                    document.getElementById('<%=txtCT4.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D4.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT4.ClientID%>').value = "1";
                }
            }
            if (val == "5") {
                var iniStr1 = document.getElementById('<%=tbxCI_A5.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxCI_B5.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxCI_C5.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=tbxCI_D5.ClientID%>').value = "";
                    document.getElementById('<%=txtCT5.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D5.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT5.ClientID%>').value = "1";
                }
            }
            if (val == "6") {
                var iniStr1 = document.getElementById('<%=tbxCI_A6.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr2 = document.getElementById('<%=tbxCI_B6.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxCI_C6.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                    document.getElementById('<%=tbxCI_D6.ClientID%>').value = "";
                    document.getElementById('<%=txtCT6.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D6.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT6.ClientID%>').value = "1";
                }
            }
            if (val == "7") {
                //var iniStr1 = document.getElementById('<%=tbxCI_A7.ClientID%>').value;
                //var nStr_hypen1 = iniStr1.replace(/-/g, '');
                //var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                //var iniStr2 = document.getElementById('<%=tbxCI_B7.ClientID%>').value;
                //var nStr_hypen2 = iniStr2.replace(/-/g, '');
                //var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                var iniStr3 = document.getElementById('<%=tbxCI_C7.ClientID%>').value;
                var nStr_hypen3 = iniStr3.replace(/-/g, '');
                var nStr_space3 = nStr_hypen3.replace(/ /g, '');

                //if (nStr_space1.length < 1 || nStr_space2.length < 1 || nStr_space3.length < 1) {
                if (nStr_space3.length < 1) {
                    document.getElementById('<%=tbxCI_D7.ClientID%>').value = "";
                    document.getElementById('<%=txtCT7.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D7.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT7.ClientID%>').value = "1";
                }
            }
            if (val == "8") {
                var iniStr1 = document.getElementById('<%=tbxCI_C8.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=tbxCI_D8.ClientID%>').value = "";
                    document.getElementById('<%=txtCT3.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=tbxCI_D8.ClientID%>').value = _AccNo;
                    document.getElementById('<%=txtCT8.ClientID%>').value = "1";
                }
            }
        }


        function validateGLProceed() {
            if (!$('#<%=rdbAndon.ClientID %> input[type=radio]:checked').val()) {
                alert("No selected GL Andon Or o selected Andon on re-operation");
                return false;
            } else {
                return askConfirm('You are about to Proceed this BM Request, do you want to continue?');
            }
        }



        function validateEMaking() {
            if (document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').value == "" && document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').value != "TELEKO EVIDENCE") {
                alert("Evidence Remarks field is empty, please try again.");
                return false;
            } else if (document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').selectedIndex  == 0) {
                alert("No selected category, please try again.");
                return false;
            } else if (document.getElementById('<%=oFile.ClientID%>').value == "") {
                if (document.getElementById('<%=chbE_NA.ClientID%>').checked != true) {
                    alert("No selected file to upload, please try again.");
                    return false;
                }
            } else {
                return askConfirm('You are about to Upload Evidence for this BM Request, do you want to continue?');
            }
}

function validateEMaking_After() {
    if (document.getElementById('<%=tbxBMEvidence_Desc_After.ClientID%>').value == "" && document.getElementById('<%=tbxBMEvidence_Category_After.ClientID%>').value != "TELEKO EVIDENCE") {
                  alert("Evidence Remarks field is empty, please try again.");
                  return false;
              } else if (document.getElementById('<%=tbxBMEvidence_Category_After.ClientID%>').selectedIndex  == 0) {
                alert("No selected category, please try again.");
                return false;
            } else if (document.getElementById('<%=oFile_After.ClientID%>').value == "") {
                if (document.getElementById('<%=chbE_NA_After.ClientID%>').checked != true) {
                    alert("No selected file to upload, please try again.");
                    return false;
                }
            } else {
                return askConfirm('You are about to Upload Evidence for this BM Request, do you want to continue?');
            }
}

function changebtnText() {
    var chbval = $('.chbE_NA:checked').val();
    console.log(chbval);
}
function changebtnText_After() {
    var chbval = $('.chbE_NA_After:checked').val();
    console.log(chbval);
}

function validateEMakingUpdate() {
    if (document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').value == "" && document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').value != "TELEKO EVIDENCE") {
        alert("Evidence Remarks field is empty, please try again.");
        return false;
    } else if (document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').selectedIndex  == 0) {
                alert("No selected category, please try again.");
                return false;            
            } else {
                return askConfirm('You are about to Update Evidence for this BM Request, do you want to continue?');
            }
    }

    function validateEMakingUpdate_After() {
        if (document.getElementById('<%=tbxBMEvidence_Desc_After.ClientID%>').value == "" &&
            document.getElementById('<%=tbxBMEvidence_Category_After.ClientID%>').value != "TELEKO EVIDENCE") {
            alert("Evidence Remarks field is empty, please try again.");
            return false;
        }
        if (document.getElementById('<%=tbxBMEvidence_Category_After.ClientID%>').selectedIndex == 0) {
            alert("No selected category, please try again.");
            return false;
        }
        return askConfirm('You are about to Update Evidence for this BM Request, do you want to continue?');
    }

    function cSetup() {
        if (document.getElementById('<%=ddlSetup.ClientID%>').selectedIndex == 4) {
            document.getElementById('<%=tbxOPOthers.ClientID%>').disabled = false;
        }
        else {
            document.getElementById('<%=tbxOPOthers.ClientID%>').value = "";
            document.getElementById('<%=tbxOPOthers.ClientID%>').disabled = true;
        }
    }

    function DropIC() {
        var acc = <%=inAccountNo %>;
            if (document.getElementById('<%=tbxDropICCheck.ClientID%>').value != "") {
                document.getElementById('<%=tbxDropICTreatedBy.ClientID%>').value = acc;
            }
            else {
                document.getElementById('<%=tbxDropICTreatedBy.ClientID%>').value = ""
            }
        }

        function validateIsHandlingBM() {
            
            if (document.getElementById('<%=tbxIsHandlingBM.ClientID%>').value == "0") {
                return askConfirm('You are about to approve this BM Request, do you want to continue?');
            } else {
                return askConfirm('You have an ON-GOING BM, Do you want to STOP/ON HOLD your current BM?');
            }
        }


        function askConfirm(msg)
        {
            if(confirm(msg))
                return true;
            else
            { 
                return false;
            }
        }

    </script>

    <link href="<%: ResolveUrl("~/Assets/CSS/css/select2.min.css") %>" rel="stylesheet" />

    <script src="../../Assets/JS/select2.min.js"></script>

    <script type="text/javascript">

        $(document).ready(function () {    

            $("#<%=ddlMCNo.ClientID%>").select2({

                placeholder: "Select Item",

                allowClear: true

            });

            $("#<%=ddlRequestItem.ClientID%>").select2({

                placeholder: "Select Item",

                allowClear: true

            });

            $("#<%=ddlAccRequestItem.ClientID%>").select2({

                placeholder: "Select Item",

                allowClear: true

            });

        });

    </script>

    <ajaxToolkit:TabContainer ID="TabContainer1" runat="server" ActiveTabIndex="6">

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel1" ID="tpDetailsOfRequest" Visible="False">

            <HeaderTemplate>
                DETAILS OF REQUEST
            </HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlDetailOfReq" runat="server" DefaultButton="HiddenButton">
                    <div>
                        <table class="ems-width-100-pct">
                            <tr>
                                <td class="css-header">DETAILS OF REQUEST
                                    <asp:Button ID="HiddenButton" OnClientClick="return false;" runat="server" Text="Button" CssClass="ems-initially-hidden"></asp:Button></td>
                            </tr>
                            <tr>
                                <td>
                                    <asp:PlaceHolder runat="server" ID="ErrorMessage">
                                        <p class="text-danger">
                                            <asp:Literal runat="server" ID="FailureText" />
                                        </p>
                                    </asp:PlaceHolder>
                                </td>
                            </tr>
                        </table>
                        <table class="ems-width-100-pct">
                            <tr>
                                <td colspan="2" class="req-valign-top">
                                    <asp:Panel ID="Tb1" runat="server">
                                        <table class="nav-justified">
                                            <tr>
                                                <td class="auto-style1">TESTER NO:<asp:RequiredFieldValidator ID="RequiredFieldValidator7" runat="server" ControlToValidate="tbxTesterNo" ErrorMessage="[DOR] - NoTester No" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                </td>
                                                <td>
                                                    <asp:TextBox ID="tbxTesterNo" runat="server" AutoPostBack="True" CssClass="css-input50"></asp:TextBox>

                                                    <span class="auto-style20">(Please scan Tester QR Code)</span></td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">CELL LINE:<asp:RequiredFieldValidator ID="RequiredFieldValidator12" runat="server" ControlToValidate="tbxCellLine" ErrorMessage="[DOR] - No Cell Line" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                </td>
                                                <td>
                                                    <asp:TextBox ID="tbxCellLine" runat="server" CssClass="css-input50"></asp:TextBox>
                                                </td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">MACHINE NO:<asp:RequiredFieldValidator ID="rfvddlMCNo" runat="server" ControlToValidate="ddlMCNo" ErrorMessage="[DOR] - No Selected Machine" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                </td>
                                                <td>
                                                    <asp:DropDownList ID="ddlMCNo" runat="server" AutoPostBack="True" CssClass="form-control input-sm css-combobox50" ValidationGroup="vgFormMain" OnSelectedIndexChanged="ddlMCNo_SelectedIndexChanged1">
                                                    </asp:DropDownList>
                                                </td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">CLASSIFICATION:<asp:RequiredFieldValidator ID="rfvPMCategory" runat="server" ControlToValidate="ddlOPClassification" ErrorMessage="[DOR] - No Selected PM Category" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                <td>
                                                    <asp:DropDownList ID="ddlOPClassification" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">CONDITION:<asp:RequiredFieldValidator ID="rfvddlMCStatus" runat="server" ControlToValidate="ddlMCStatus" ErrorMessage="[DOR] - No Selected Machine Status" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                <td>
                                                    <asp:DropDownList ID="ddlMCStatus" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain">
                                                        <asp:ListItem Value="0">Select</asp:ListItem>
                                                        <asp:ListItem Value="On-Stop">On-Stop</asp:ListItem>
                                                        <asp:ListItem Value="Operational">Operational</asp:ListItem>
                                                    </asp:DropDownList>
                                                </td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">TESTER TYPE:<asp:RequiredFieldValidator ID="rfvtestertype" runat="server" ControlToValidate="tbxTesterType" ErrorMessage="[DOR] - No Machine Type input" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                <td>
                                                    <asp:TextBox ID="tbxTesterType" runat="server" CssClass="css-input50" Enabled="False"></asp:TextBox>
                                                </td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">
                                                    <% If hfLocation.Value.ToString() <> "LSI3-4F" Then %>
                                            OS PROGRAM
                                          <% End if %>

                                                </td>
                                                <td>
                                                    <% If hfLocation.Value.ToString() <> "LSI3-4F" Then %>
                                                    <asp:TextBox ID="tbxOSTester" runat="server" CssClass="css-input50"></asp:TextBox>
                                                    <% End if %>
                                                </td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">
                                                    <asp:Label runat="server" ID="lblFTProgram">FT PROGRAM</asp:Label><asp:RequiredFieldValidator ID="rfvFTProgram" runat="server" ControlToValidate="tbxFTProgram" ErrorMessage="[DOR] - No FTProgram input" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                <td>
                                                    <asp:TextBox ID="tbxFTProgram" runat="server" CssClass="css-input50" AutoPostBack="True"></asp:TextBox>
                                                    <span class="auto-style20">(Please scan FTOIS)</span>
                                                </td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style1">
                                                <td>
                                            </tr>
                                        </table>
                                    </asp:Panel>
                                </td>
                                <td class="req-w-4-pct">&nbsp;</td>
                                <td colspan="2" class="req-w-48-pct req-valign-top">
                                    <table class="nav-justified">
                                        <tr>
                                            <td class="auto-style1">LOT NO:<asp:RequiredFieldValidator ID="rfvLOTNo" runat="server" ControlToValidate="tbxLOTNo" ErrorMessage="[DOR] - LOT Number Field is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLOTNo" runat="server" AutoPostBack="True" CssClass="css-input50" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">DEVICE NAME:<asp:RequiredFieldValidator ID="rfvDeviceName" runat="server" ControlToValidate="tbxDeviceName" ErrorMessage="[DOR] - Device Name Field is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxDeviceName" runat="server" CssClass="css-input50" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">

                                                <% If (Me.txtReqProc.Text <> "EDS") Then %>
                                              PACKAGE:
                                                      <% If Me.lblBMStatusID.Text = "0" Then %>
                                                <asp:RequiredFieldValidator ID="rfvPKGName" runat="server" ErrorMessage="[DOR] - Package Name Field is Empty" SetFocusOnError="True" ControlToValidate="tbxPKGName" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <% End if %>
                                                <% End if %>
                                            </td>
                                            <td>




                                                <% If (Me.txtReqProc.Text <> "EDS") Then %>

                                                <asp:TextBox ID="tbxPKGName" runat="server" CssClass="css-input50" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>

                                                <% End if %>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">SHIPMENT DATE:<asp:RequiredFieldValidator ID="rfvShpDate" runat="server" ErrorMessage="[DOR] - Shipment Date Field is Empty" SetFocusOnError="True" ControlToValidate="tbxShipmentDate" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>

                                                <asp:TextBox ID="tbxShipmentDate" runat="server" CssClass="css-input50" TextMode="Date"></asp:TextBox>

                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">&nbsp;</td>
                                            <td>
                                                <asp:TextBox ID="tbxAcceptQRCode" runat="server" CssClass="css-input_B_50 ems-text-black" AutoPostBack="True"></asp:TextBox>
                                                &nbsp;<asp:Button ID="btnNoQR" runat="server" Text="No QR" OnClick="btnNoQR_Click" CausesValidation="False" />
                                            </td>
                                        </tr>
                                        <% If (Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "") Then %>
                                        <tr>
                                            <td class="auto-style1">WAFER NO:
                                                <% If Me.lblBMStatusID.Text = "0" Then %>
                                                <asp:RequiredFieldValidator ID="rfvWaferNo" runat="server" ErrorMessage="[DOR] - Wafer No Field is Empty" SetFocusOnError="True" ControlToValidate="tbxWafer" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <%End If%>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxWafer" runat="server" CssClass="css-input_B_50"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <%End If%>
                                        <tr>
                                            <td colspan="2">&nbsp</td>
                                        </tr>

                                        <tr>
                                            <td class="css-header" colspan="2">
                                                <asp:Label runat="server" ID="lblProbeRing">PROBE RING</asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">
                                                <table>
                                                    <tr class="auto-style1">
                                                        <td class="auto-style30">
                                                            <asp:Label runat="server" ID="lblProbeRngBefore">BEFORE</asp:Label><asp:RequiredFieldValidator ID="rfvProbeRngBefore" runat="server" ControlToValidate="txtProbeRngBefore" ErrorMessage="[DOR] - No Value in Probe Ring Before" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                        <td class="req-w-35-pct">
                                                            <asp:TextBox ID="txtProbeRngBefore" runat="server" CssClass="auto-style29 req-w-140px"></asp:TextBox></td>
                                                        <td class="auto-style31">&nbsp<asp:Label runat="server" ID="lblProbeRngAfter">AFTER</asp:Label><asp:RequiredFieldValidator ID="rfvProbeRngAfter" runat="server" ControlToValidate="txtProbeRngAfter" ErrorMessage="[DOR] - No Value in Probe Ring After" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                        <td class="req-w-35-pct">
                                                            <asp:TextBox ID="txtProbeRngAfter" runat="server" CssClass="auto-style29 req-w-140px"></asp:TextBox></td>
                                                    </tr>
                                                </table>
                                            </td>
                                        </tr>
                                        <tr>
                                            <% If hfLocation.Value.ToString() = "LSI3-4F" Then %>
                                            <td class="css-header" colspan="2">
                                                <asp:Label runat="server" ID="lblIronPlate">IRON PLATE</asp:Label>

                                            </td>
                                            <%End If%>
                                        </tr>
                                    <td colspan="2">
                                        <table>
                                            <% If hfLocation.Value.ToString() = "LSI3-4F" Then %>
                                            <tr class="auto-style1">
                                                <td class="auto-style30">
                                                    <asp:Label runat="server" ID="lblIronPlateBefore">BEFORE</asp:Label><asp:RequiredFieldValidator ID="rfvIronPlateBefore" runat="server" ControlToValidate="txtIronPlateBefore" ErrorMessage="[DOR] - No Value in Iron Plate Before" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                <td class="req-w-35-pct">
                                                    <asp:TextBox ID="txtIronPlateBefore" runat="server" CssClass="auto-style29 req-w-140px"></asp:TextBox></td>
                                                <td class="auto-style31">&nbsp<asp:Label runat="server" ID="lblIronPlateAfter">AFTER</asp:Label>
                                                    <asp:RequiredFieldValidator ID="rfvIronPlateAfter" runat="server" ControlToValidate="txtIronPlateAfter" ErrorMessage="[DOR] - No Value in Iron Plate After" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                <td class="req-w-35-pct">
                                                    <asp:TextBox ID="txtIronPlateAfter" runat="server" CssClass="auto-style29 req-w-140px"></asp:TextBox></td>
                                            </tr>
                                            <%End If%>
                                        </table>
                                    </td>
                            </tr>

                        </table>
                        </td>
                        </tr>                        
                        <tr>
                            <td class="auto-style1">
                                <asp:DropDownList ID="DDLOPBMUnitID" runat="server" ValidationGroup="vgFormMain" Visible="False">
                                </asp:DropDownList>
                                <asp:DropDownList ID="ddlRequestItem" runat="server" AutoPostBack="True" OnSelectedIndexChanged="ddlRequestItem_SelectedIndexChanged" ValidationGroup="vgFormMain" Visible="False">
                                </asp:DropDownList>
                            </td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                            <td class="css-header req-w-48-pct" colspan="2">STATE THE SITUATION AND PHENOMENOM IN DETAIL</td>
                            <td class="req-w-4-pct"></td>
                            <td class="css-header req-w-48-pct" colspan="2">ANDON

                            </td>
                        </tr>
                        <tr>
                            <td colspan="2" class="req-valign-top">
                                <asp:Panel ID="Tb2" runat="server">
                                    <table class="ems-width-100-pct">
                                        <tr>
                                            <td class="auto-style1">OP REQUEST DATE/ TIME:</td>
                                            <td>
                                                <asp:TextBox ID="tbxDateOfOccurrence" runat="server" CssClass="css-input50" Enabled="False" ReadOnly="True">-----------</asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="css-td40percent">PD GL REQUEST DATE/ TIME:</td>
                                            <td class="auto-style19">
                                                <asp:TextBox ID="tbxGLConfirmOPReq" runat="server" CssClass="css-input50" Enabled="False" ReadOnly="True">-----------</asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">
                                                <asp:Label runat="server" ID="lblTestNoNg">TEST NO. NG/ OTHERS:</asp:Label><asp:RequiredFieldValidator ID="rfvddlRequestItem0" runat="server" ControlToValidate="tbxTestNoNG" ErrorMessage="[DOR] - No Test No. NG" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxTestNoNG" runat="server" CssClass="css-input50"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">LOT NG SAMPLE DATA :<asp:RequiredFieldValidator ID="rfvddlRequestItem1" runat="server" ControlToValidate="tbxLotNG" ErrorMessage="[DOR] - No Lot Sample Data Check" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotNG" runat="server" CssClass="css-input50"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">
                                                <asp:Label runat="server" ID="lblKSampleData">GOLDEN SAMPLE DATA :</asp:Label><asp:RequiredFieldValidator ID="rfvddlRequestItem2" runat="server" ControlToValidate="tbxKeepSample" ErrorMessage="[DOR] - No Keep Sample Data Check" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxKeepSample" runat="server" CssClass="css-input50"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">BIN CATEGORY:<asp:RequiredFieldValidator ID="rfvddlRequestItem3" runat="server" ControlToValidate="tbxreqBinCat" ErrorMessage="[DOR] - No BIN Category" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><asp:TextBox ID="tbxreqBinCat" runat="server" CssClass="css-nocolor req-w-16px"></asp:TextBox>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxBinCat" runat="server" CssClass="css-input50"></asp:TextBox>
                                            </td>
                                        </tr>

                                        <tr>
                                            <td></td>
                                            <td>
                                                <asp:Label ID="Label12" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="6"></asp:Label>
                                                <asp:Label ID="Label13" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="7"></asp:Label>
                                                <asp:Label ID="Label14" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="8"></asp:Label>
                                                <asp:Label ID="Label25" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="9"></asp:Label>
                                                <asp:Label ID="Label26" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="10"></asp:Label>
                                                <asp:Label ID="Label27" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="11"></asp:Label>
                                                <asp:Label ID="Label28" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="12"></asp:Label>
                                                <asp:Label ID="Label29" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="13"></asp:Label>
                                                <asp:Label ID="Label30" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="14"></asp:Label>
                                            </td>
                                        </tr>

                                        <tr>
                                            <td></td>
                                            <td>
                                                <asp:CheckBox runat="server" ID="chkbin6" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin7" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin8" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin9" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin10" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin11" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin12" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin13" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin14" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                            </td>
                                        </tr>

                                        <tr>
                                            <td>&nbsp</td>
                                        </tr>

                                        <tr>
                                            <td></td>
                                            <td>
                                                <asp:Label ID="Label31" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="15"></asp:Label>
                                                <asp:Label ID="Label32" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="16"></asp:Label>
                                                <asp:Label ID="Label33" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="17"></asp:Label>
                                                <asp:Label ID="Label34" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="18"></asp:Label>
                                                <asp:Label ID="Label35" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="19"></asp:Label>
                                                <asp:Label ID="Label36" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="29"></asp:Label>
                                                <asp:Label ID="Label37" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="30"></asp:Label>
                                                <asp:Label ID="Label38" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="31"></asp:Label>
                                                <asp:Label ID="Label4" runat="server" CssClass="Text-Center req-display-inline-block req-w-24px" Text="N/A"></asp:Label>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td></td>
                                            <td>
                                                <asp:CheckBox runat="server" ID="chkbin15" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin16" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin17" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin18" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin19" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin29" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin30" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin31" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                                <asp:CheckBox runat="server" ID="chkbin32" CssClass="Text-Center req-display-inline-block req-w-24px" onchange="CheckBinCat();" />
                                            </td>
                                        </tr>

                                        <tr>
                                            <td></td>
                                            <td>
                                                <asp:Label ID="Label39" runat="server" Text="(Please Select which category is NG?)" CssClass="ems-text-danger"></asp:Label>
                                            </td>
                                        </tr>

                                        <tr>
                                            <td>
                                                <asp:TextBox ID="txtReqProc" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" CssClass="req-w-10px"></asp:TextBox></td>
                                        </tr>

                                        <tr>
                                            <td>&nbsp</td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">
                                                <asp:Label runat="server" ID="lblFpCheck">FPC CHECK</asp:Label><asp:RequiredFieldValidator ID="rfvfpcheck" runat="server" ControlToValidate="ddlFPCheck" ErrorMessage="[DOR] - No Value Seleceted FPC Check" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:DropDownList ID="ddlFPCheck" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Pass"></asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>

                                        <tr>
                                            <td class="auto-style1">REMARKS:<asp:RequiredFieldValidator ID="rfvddlNGDetectionCircumtances" runat="server" ControlToValidate="ddlOPRemarks" ErrorMessage="[DOR] - No Selected Remarks" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:DropDownList ID="ddlOPRemarks" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Stable NG">Stable NG</asp:ListItem>
                                                    <asp:ListItem Value="Unstable Testing">Unstable Testing</asp:ListItem>
                                                    <asp:ListItem Value="Re-occurrence">Re-occurrence</asp:ListItem>
                                                    <asp:ListItem Value="Device NG Confirmation">Device NG Confirmation</asp:ListItem>
                                                    <asp:ListItem Value="Quality Andon">Quality Andon</asp:ListItem>
                                                    <asp:ListItem Value="Fyi/Fqi Investigation">Fyi/Fqi Investigation</asp:ListItem>
                                                    <asp:ListItem Value="Others">Others</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">DESIGNATION:<asp:RequiredFieldValidator ID="RequiredFieldValidator6" runat="server" ControlToValidate="ddlDesignation" ErrorMessage="[DOR] - No Selected Designation" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:DropDownList ID="ddlDesignation" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Urgent">Urgent</asp:ListItem>
                                                    <asp:ListItem Value="Delay">Delay</asp:ListItem>
                                                    <asp:ListItem Value="Normal">Normal</asp:ListItem>
                                                    <asp:ListItem Value="Special">Special</asp:ListItem>
                                                    <asp:ListItem Value="Monetary">Monetary</asp:ListItem>
                                                    <asp:ListItem Value="Continues">Continues</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1 req-valign-top">MACHINE CONDITION:<asp:RequiredFieldValidator ID="rfvddlNGDetectionCircumtances0" runat="server" ControlToValidate="ddlSetup" ErrorMessage="[DOR] - No Selected Setup" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:DropDownList ID="ddlSetup" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain" onchange="cSetup();">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Newly Set-up">Newly Set-up</asp:ListItem>
                                                    <asp:ListItem Value="Lot Change only">Lot Change only</asp:ListItem>
                                                    <asp:ListItem Value="Device changed only">Device changed only</asp:ListItem>
                                                    <asp:ListItem Value="Others">Others</asp:ListItem>
                                                </asp:DropDownList>
                                                <br />
                                                <asp:TextBox ID="tbxOPOthers" runat="server" CssClass="css-input50" Enabled="False"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">LOT CONDITION:<asp:RequiredFieldValidator ID="rfvOccurrenceFreq" runat="server" ControlToValidate="ddlOPPosition" ErrorMessage="[DOR] - No Selected Lot Position" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:DropDownList ID="ddlOPPosition" runat="server" CssClass="css-combobox50">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Start of Lot">Start of Lot</asp:ListItem>
                                                    <asp:ListItem Value="Middle of Lot">Middle of Lot</asp:ListItem>
                                                    <asp:ListItem Value="End of Lot">End of Lot</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">TEST FLOW<asp:RequiredFieldValidator ID="rfvddlRequestItem4" runat="server" ControlToValidate="ddlTestFlow" ErrorMessage="[DOR] - No Selected Test Flow" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:DropDownList ID="ddlTestFlow" runat="server" CssClass="css-combobox50">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="OS">OS</asp:ListItem>
                                                    <asp:ListItem Value="A1">A1</asp:ListItem>
                                                    <asp:ListItem Value="A2">A2</asp:ListItem>
                                                    <asp:ListItem Value="A3">A3</asp:ListItem>
                                                    <asp:ListItem Value="A4">A4</asp:ListItem>
                                                    <asp:ListItem Value="A5">A5</asp:ListItem>
                                                    <asp:ListItem Value="A8">A8</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <% If (Me.txtReqProc.Text <> "EDS") Then %>
                                            <td class="auto-style1 req-valign-top">DUT CH./ Or DUT No. NG:
                                                <% If Me.lblBMStatusID.Text = "0" Then %>
                                                <asp:RequiredFieldValidator ID="rfvddlRequestItem5" runat="server" ControlToValidate="txtCT13" ErrorMessage="[DOR] - No DUT CH data" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <%End If%>
                                                <asp:TextBox ID="txtCT13" runat="server" CssClass="css-nocolor req-w-16px"></asp:TextBox>
                                            </td>
                                            <td>
                                                <asp:Label ID="Label17" runat="server" Text="A/1" CssClass="Text-Center req-display-inline-block req-w-40px"></asp:Label>
                                                <asp:Label ID="Label18" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="B/2"></asp:Label>
                                                <asp:Label ID="Label19" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="C/3"></asp:Label>
                                                <asp:Label ID="Label20" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="D/4"></asp:Label>
                                                <asp:Label ID="Label21" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="E/5"></asp:Label>
                                                <asp:Label ID="Label22" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="F/6"></asp:Label>
                                                <asp:Label ID="Label23" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="G/7"></asp:Label>
                                                <asp:Label ID="Label24" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="H/8"></asp:Label>
                                                <asp:Label ID="Label40" runat="server" CssClass="Text-Center req-display-inline-block req-w-34px" Text="Greater_8Ch"></asp:Label>
                                            </td>
                                            <%End If%>
                                        </tr>
                                        <tr>
                                            <td></td>
                                            <td>
                                                <% If (Me.txtReqProc.Text <> "EDS") Then %>

                                                <asp:CheckBox runat="server" ID="chkboxDUT1" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT2" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT3" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT4" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT5" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT6" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT7" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT8" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <asp:CheckBox runat="server" ID="chkboxDUT9" CssClass="Text-Center req-display-inline-block req-w-34px" onchange="CheckDURVal();" />
                                                <br />
                                                <asp:Label ID="Label41" runat="server" Text="(Please select what channel/DUT are NG)" CssClass="ems-text-danger"></asp:Label>
                                                <br />
                                                <br />
                                                <%End If%>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1 req-valign-text-top">TESTBOARD/TESTBOX No. NG:<asp:RequiredFieldValidator ID="rfvddlRequestItem6" runat="server" ControlToValidate="tbxBoardBox" ErrorMessage="[DOR] - No Box No Data" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><asp:TextBox ID="txtCT14" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxBoardBox" MaxLength="50" runat="server" CssClass="css-input50 req-w-250px"></asp:TextBox>
                                                <br />
                                                <asp:Label ID="Label42" runat="server" Text="(Please input TESTBOARD/TESTBOX number NG?)" CssClass="ems-text-danger"></asp:Label>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>&nbsp</td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">
                                                <asp:Label runat="server" ID="lblSubDutNo">SUB-DUT NO. NG:</asp:Label><asp:RequiredFieldValidator ID="rfvddlRequestItem7" runat="server" ControlToValidate="tbxTestNoNG" ErrorMessage="[DOR] - No Test No. NG" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxSubDUT" runat="server" CssClass="css-input50"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">FREQUENCY:<asp:RequiredFieldValidator ID="rfvddlRequestItem8" runat="server" ControlToValidate="tbxFreq" ErrorMessage="[DOR] - No Frequency" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxFreq" runat="server" CssClass="css-input50"></asp:TextBox>
                                                &nbsp;Min. Pcs.</td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">
                                                <asp:Label ID="lblGLTesterQRScan" runat="server">GL SCAN TESTER QR:</asp:Label>
                                                <%If (Me.lblBMStatusID.Text = "4" Or Me.userData_Position.Text = "GL") Then %><asp:RequiredFieldValidator ID="RFVGLTesterQRScan" runat="server" ControlToValidate="txtGLtoTEIQRValid" ErrorMessage="[DOR] -Scan tester QR Code to confirmed TE BM Done " SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %></td>
                                            <td>
                                                <asp:TextBox ID="txtGLtoTEIQRValid" runat="server" AutoPostBack="True" CssClass="css-input50"></asp:TextBox><span class="auto-style20">&nbsp;<asp:Label ID="lblGLTesterQR" runat="server">
                                                    <asp:Label runat="server" ID="lblPleasescanQR">(Please scan Tester QR Code)</asp:Label>
                                                </asp:Label></span> </td>
                                        </tr>

                                        <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                        <tr>
                                            <td class="auto-style1">SOCKET BOARD:</td>
                                            <td>
                                                <asp:TextBox ID="tbxSocketBoard" runat="server" CssClass="css-input50"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <%End If%>
                                        <tr>

                                            <td class="css-header" colspan="2">
                                                <asp:Label runat="server" ID="lblTotalQuantity">TOTAL QUANTITY ( Enter handler counter and actual visual NG)</asp:Label></td>

                                        </tr>
                                        <tr>
                                            <td colspan="2">
                                                <table id="tblTotalQty" runat="server" class="css-tablewBorder" border="1">
                                                    <tr runat="server">
                                                        <td runat="server" class="ems-align-center req-w-12-pct">ITEM</td>
                                                        <td runat="server" class="ems-align-center req-w-17-pct">CHECKED BY</td>
                                                        <td runat="server" class="ems-align-center req-w-11-pct">PASS</td>
                                                        <td runat="server" class="ems-align-center req-w-11-pct">FAIL</td>
                                                        <td runat="server" class="ems-align-center req-w-11-pct">TTL</td>
                                                        <td runat="server" class="ems-align-center req-w-12-pct">TE VISUAL</td>
                                                        <td runat="server" class="ems-align-center req-w-12-pct">CONFIRMATION</td>
                                                        <td runat="server" class="ems-align-center req-w-10-pct"></td>
                                                    </tr>
                                                    <tr runat="server">
                                                        <td rowspan="2" runat="server" class="ems-align-center">BEFORE
                                                        </td>
                                                        <td rowspan="2" runat="server">
                                                            <asp:TextBox ID="tbxCheckedBy1" runat="server" CssClass="css-input100" onkeydown="return false"></asp:TextBox></td>
                                                        <td colspan="4" rowspan="2" runat="server">

                                                            <asp:TextBox ID="TextBox1" runat="server" CssClass="css-input100 ems-border-style-solid ems-text-danger ems-align-center ems-width-100-pct" ReadOnly="True" Text="See attach Picture Evidence"></asp:TextBox>

                                                            <asp:TextBox ID="tbxPass1" runat="server" CssClass="css-input100" Text="0" Visible="False"></asp:TextBox>

                                                            <asp:TextBox ID="tbxFail1" runat="server" CssClass="css-input100" Text="0" Visible="False"></asp:TextBox>

                                                            <asp:TextBox ID="tbxTTL1" runat="server" Text="0" Visible="False" onkeydown="return false;" CssClass="css-input100"></asp:TextBox>

                                                            <asp:TextBox ID="tbxVisual1" runat="server" Text="0" Visible="False" CssClass="css-input100" Enabled="False"></asp:TextBox></td>
                                                        <td runat="server">
                                                            <asp:TextBox ID="tbxTESign" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" ReadOnly="True"></asp:TextBox></td>
                                                        <td runat="server">TE Sign</td>
                                                    </tr>
                                                    <tr runat="server">
                                                        <td runat="server">
                                                            <asp:TextBox ID="tbxPDSign1" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" ReadOnly="True"></asp:TextBox></td>
                                                        <td runat="server">PD Sign</td>
                                                    </tr>
                                                    <tr runat="server">
                                                        <td runat="server" class="ems-align-center">AFTER <% If lblBMStatusID.Text = "3" Then %> <%End If%>
                                                        </td>
                                                        <td runat="server">
                                                            <asp:TextBox ID="tbxCheckedBy2" runat="server" CssClass="css-input100" onkeydown="return false"></asp:TextBox></td>
                                                        <td rowspan="2" colspan="4" runat="server">
                                                            <asp:TextBox ID="TextBox2" runat="server" CssClass="css-input100 ems-border-style-solid ems-text-danger ems-align-center ems-width-100-pct" ReadOnly="True" Text="See attach Picture Evidence"></asp:TextBox>


                                                            <asp:TextBox ID="tbxPass2" runat="server" CssClass="css-input100" Text="0" Visible="False"></asp:TextBox>

                                                            <asp:TextBox ID="tbxFail2" runat="server" CssClass="css-input100" Text="0" Visible="False"></asp:TextBox>

                                                            <asp:TextBox ID="tbxTTL2" runat="server" CssClass="css-input100" Text="0" Visible="False"></asp:TextBox>

                                                            <asp:TextBox ID="tbxVisual2" runat="server" CssClass="css-input100" Text="0" Visible="False"></asp:TextBox>
                                                        </td>
                                                        <td runat="server">
                                                            <asp:TextBox ID="tbxPDSign2" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" ReadOnly="True"></asp:TextBox></td>
                                                        <td runat="server">PD Sign</td>
                                                    </tr>
                                                </table>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">
                                                <asp:Label ID="lblBMStatusID" runat="server" Visible="False" Text="0"></asp:Label>
                                                <asp:Label ID="lblEvidenc_AfterRef" runat="server" Text="0" Visible="False"></asp:Label>
                                                <asp:Label ID="lblEvidenc_AfterRef_After" runat="server" Text="0" Visible="False"></asp:Label>
                                            </td>
                                            <td>
                                                <asp:Label ID="lblbmID" runat="server" Visible="False"></asp:Label><asp:Label ID="lblTotalStopTime" runat="server" Visible="False"></asp:Label><asp:Label ID="d" runat="server" Visible="False"></asp:Label><asp:Label ID="lblbmIDONHOLD" runat="server" Visible="False"></asp:Label><asp:Label ID="lblLastBMStop" runat="server" Visible="False"></asp:Label><asp:Label ID="lblLastBMContinue" runat="server" Visible="False"></asp:Label>
                                                <asp:TextBox ID="tbxIsHandlingBM" runat="server" Text="0" CssClass="css-nocolor"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style1">
                                                <asp:Label ID="lblSession" runat="server" Visible="False"></asp:Label></td>
                                            <td>
                                                <asp:Label ID="lblTurnover" runat="server" Visible="False" />
                                            </td>
                                            <td>&nbsp;</td>
                                        </tr>

                                        <% If lblTurnover.Text = "CC" Or lblTurnover.Text = "VIS" Then %>
                                        <tr>
                                            <td class="ems-text-danger req-weight-500"><strong>Status:</strong></td>
                                            <td><strong>ONGOING PES REPAIR</strong> </td>

                                        </tr>
                                        <% End if %>

                                        <% If lblBMStatusID.Text = "30" Then %>
                                        <tr>
                                            <td class="ems-text-danger req-weight-500">VALIDATED BY:</td>
                                            <td>
                                                <asp:Label runat="server" ID="lblInvalidValidatedBy" CssClass="ems-text-danger"></asp:Label></asp></td>

                                        </tr>
                                        <tr>
                                            <td class="ems-text-danger req-weight-500">INVALID REQUEST REMARKS:</td>
                                            <td>
                                                <asp:Label runat="server" ID="lblInvalidRemarks" CssClass="ems-text-danger"></asp:Label></asp></td>

                                        </tr>
                                        <tr>
                                            <td class="ems-text-danger req-weight-500">DATE/TIME:</td>
                                            <td>
                                                <asp:Label runat="server" ID="lblInvalidDate" CssClass="ems-text-danger"></asp:Label></asp></td>

                                        </tr>

                                        <tr>
                                            <asp:Label ID="lblSocketPDOnHold_Date" runat="server" Visible="False"></asp:Label>
                                            <asp:Label ID="lblSocketPDOnHold_Release" runat="server" Visible="False"></asp:Label>
                                            <asp:Label ID="lblTotalSocketPDtime" runat="server" Visible="False"></asp:Label>
                                        </tr>

                                        <% End If %>
                                    </table>
                                </asp:Panel>
                            </td>
                            <td class="req-valign-top">&nbsp;</td>
                            <td colspan="2" class="req-valign-top">
                                <table class="ems-width-100-pct">
                                    <tr>
                                        <td class="auto-style1">Issuer<%If ((userData_Position.Text = "OP" And lblBMStatusID.Text = "0") Or (userData_Position.Text = "GL" And lblBMStatusID.Text = "0")) Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator98" runat="server" ControlToValidate="rdbAQI" ErrorMessage="[DOR] -No Selected AQI" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbAQI" runat="server" RepeatDirection="Horizontal">
                                                <asp:ListItem>YES</asp:ListItem>
                                                <asp:ListItem>NO</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>GL<%If (userData_Position.Text = "GL" And (lblBMStatusID.Text = "3" Or lblBMStatusID.Text = "0")) Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server" ControlToValidate="rdbAndon" ErrorMessage="[DOR] - No OP Andon selected" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbAndon" runat="server" RepeatDirection="Horizontal">
                                                <asp:ListItem>YES</asp:ListItem>
                                                <asp:ListItem>NO</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>Person In-Charge of Re-operation<%If userData_Position.Text = "GL" And lblBMStatusID.Text = "4" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" ControlToValidate="rdbGLAndon2" ErrorMessage="[DOR] - No Andon Re-Operation Selected" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbGLAndon2" runat="server" RepeatDirection="Horizontal" Enabled="False">
                                                <asp:ListItem>YES</asp:ListItem>
                                                <asp:ListItem>NO</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td></td>
                                        <td>&nbsp;</td>
                                    </tr>
                                     <tr>
                                    <td class="css-td40percent req-valign-top">Request Evidence :</td>
                                     <td class="auto-style6">
                                     <asp:FileUpload ID="drawingphenomenon" runat="server" />
                                      <asp:Button ID="UploadButton" runat="server" Text="Upload" OnClick="UploadButton_Click" />
                                                   
                                        </td>
                                         </tr>
                                    <tr>
                                        <td colspan="2">
                                            <asp:Image ID="phenomenonImage" runat="server" CssClass="req-h-377px req-w-638px" />
                                       </td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">&nbsp;<table>
                                            <% If lblTEtoGLReturnBy.Text <> "" Then %>
                                            <tr>
                                                <td class="auto-style25">RETURN BY:</td>
                                                <td>
                                                    <asp:Label ID="lblTEtoGLReturnBy" runat="server" CssClass="ems-text-danger"></asp:Label>&nbsp;</td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style25">TE RETURN DATE:</td>
                                                <td>
                                                    <asp:Label ID="lblTEtoGLDate" runat="server" CssClass="ems-text-danger"></asp:Label>&nbsp;</td>
                                            </tr>
                                            <tr>
                                                <td class="auto-style25">TE REMARKS:</td>
                                                <td>
                                                    <asp:Label ID="lblReturntoPDRemarks" runat="server" CssClass="ems-text-danger"></asp:Label>&nbsp;</td>
                                            </tr>
                                            <% End If %>
                                        </table>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">&nbsp</td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">&nbsp</td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">&nbsp</td>
                                    </tr>
                                    <tr>
                                        <td class="css-header" colspan="2">
                                            <asp:Label runat="server" ID="lblEDSTotal">EDS TOTAL</asp:Label></td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td class="auto-style35">
                                                        <asp:Label runat="server" ID="lblDutNg">DUT NG:</asp:Label><asp:RequiredFieldValidator ID="rfvEDSDutNG" runat="server" ControlToValidate="txtEDSDutNg" ErrorMessage="[DOR] - No Value in EDS Total DUT NG" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                    <td class="auto-style34">
                                                        <asp:TextBox ID="txtEDSDutNg" runat="server" CssClass="auto-style29 req-w-130px"></asp:TextBox></td>
                                                    <td class="auto-style33">&nbsp<asp:Label runat="server" ID="lblDutCount">DUT COUNT:</asp:Label><asp:RequiredFieldValidator ID="rfvEDSDUTCount" runat="server" ControlToValidate="txtEDSDutCount" ErrorMessage="[DOR] - No Value in EDS DUT Count" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                    </td>
                                                    <td class="req-w-35-pct">
                                                        <asp:TextBox ID="txtEDSDutCount" runat="server" CssClass="auto-style29 req-w-130px"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">&nbsp</td>
                                    </tr>
                                    <tr>
                                        <td class="css-header" colspan="2">
                                            <asp:Label runat="server" ID="lblStopAdd">STOP ADDRESS</asp:Label></td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td class="auto-style39 ems-align-center">
                                                        <asp:Label runat="server" ID="lblStopAddX">X</asp:Label><asp:RequiredFieldValidator ID="RfvStopAddX" runat="server" ControlToValidate="txtStopAddX" ErrorMessage="[DOR] - No Value in STOP ADDRESS X" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                    <td>
                                                        <asp:TextBox ID="txtStopAddX" runat="server" CssClass="auto-style29 req-w-130px"></asp:TextBox></td>
                                                    <td class="auto-style40 ems-align-center">&nbsp<asp:Label runat="server" ID="lblStopAddY">Y</asp:Label><asp:RequiredFieldValidator ID="RfvStopAddY" runat="server" ControlToValidate="txtStopAddY" ErrorMessage="[DOR] - No Value in STOP ADDRESS Y" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                                    <td>
                                                        <asp:TextBox ID="txtStopAddY" runat="server" CssClass="auto-style29 req-w-130px"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">&nbsp</td>
                                    </tr>

                                    <%If (Me.lblBMStatusID.Text = "4") Or (Me.lblBMStatusID.Text = "14") Or (Me.lblBMStatusID.Text = "15") Or (Me.lblBMStatusID.Text = "11") Then %>
                                    <tr>
                                        <td class="css-header" colspan="2">
                                            <asp:Label runat="server" ID="lblStartAdd">START ADDRESS</asp:Label></td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td class="auto-style39 ems-align-center">
                                                        <asp:Label runat="server" ID="lblStartAddX">X</asp:Label>
                                                        <%If (Me.lblBMStatusID.Text = "4" Or Me.userData_Position.Text = "GL")  %>
                                                        <asp:RequiredFieldValidator ID="RfvStartAddX" runat="server" ControlToValidate="txtStartAddX" ErrorMessage="[DOR] - No Value in START ADDRESS X" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                        <% End If %>

                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="txtStartAddX" runat="server" CssClass="auto-style29 req-w-130px"></asp:TextBox></td>
                                                    <td class="auto-style40 ems-align-center">&nbsp<asp:Label runat="server" ID="lblStartAddY">Y</asp:Label>
                                                        <%If (Me.lblBMStatusID.Text = "4" Or Me.userData_Position.Text = "GL")  %>
                                                        <asp:RequiredFieldValidator ID="RfvStartAddY" runat="server" ControlToValidate="txtStartAddY" ErrorMessage="[DOR] - No Value in START ADDRESS Y" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                        <% End If %>
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="txtStartAddY" runat="server" CssClass="auto-style29 req-w-130px"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                    <% End If %>
                                </table>
                            </td>
                        </tr>

                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpOcap" Visible="False">
            <HeaderTemplate>OCAP</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlOCap" runat="server">
                    <div>
                        <table>
                            <tr>
                                <td class="css-header">OCAP</td>
                            </tr>
                            <table>
                                <tr>
                                    <td class="req-w-3-pct req-text-left"><span>SET-UP QTY <%if (userData_Position.Text = "GL") Then%>
                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator54" runat="server" ControlToValidate="txtWDSetupQty" ErrorMessage="[OCAP] - No OCAP Setup Quantity" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If%><br />
                                        <asp:TextBox ID="txtWDSetupQty" runat="server" CssClass="css-input50 ems-text-black req-w-60px"></asp:TextBox></span></td>
                                    <td class="req-w-3-pct req-text-left"><span>WIP QTY<%if (userData_Position.Text = "GL") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator55" runat="server" ControlToValidate="txtWDWIPQty" ErrorMessage="[OCAP] - No OCAP WIP Quantity" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If%><br />
                                        <asp:TextBox ID="txtWDWIPQty" runat="server" CssClass="css-input50 ems-text-black req-w-60px"></asp:TextBox></span></td>
                                    <td class="req-w-10-pct req-text-left"><span>BOX/BOARD QTY<%if (userData_Position.Text = "GL") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator56" runat="server" ControlToValidate="txtWDBoxBoardQty" ErrorMessage="[OCAP] - No OCAP Box/Board Quantity" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If%><br />
                                        <asp:TextBox ID="txtWDBoxBoardQty" runat="server" CssClass="css-input50 ems-text-black req-w-80px"></asp:TextBox></span></td>
                                </tr>
                            </table>
                            <tr>
                                <td>&nbsp</td>
                            </tr>
                            <tr>
                                <td>
                                    <div class="req-text-left">
                                        <asp:Panel ID="Panel7" runat="server" ScrollBars="Horizontal" CssClass="ems-width-100-pct ems-align-center">
                                            <div class="req-text-left">
                                                <asp:GridView ID="GridView4" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid ems-grid-no-right-margin" PageSize="100">
                                                    <Columns>
                                                        <asp:BoundField DataField="BMOCAPName" HeaderText="CHECK ITEMS">
                                                            <HeaderStyle CssClass="ems-nowrap" />
                                                            <ItemStyle CssClass="ems-wrap req-text-left" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMOCAPCheckingMethod" HeaderText="CHECKING METHOD">
                                                            <HeaderStyle CssClass="ems-nowrap" />
                                                            <ItemStyle CssClass="ems-wrap req-text-left" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMOCAPTreatmentAction" HeaderText="TREATMENT / ACTION">
                                                            <HeaderStyle CssClass="ems-nowrap" />
                                                            <ItemStyle CssClass="ems-wrap req-text-left" />
                                                        </asp:BoundField>

                                                        <asp:TemplateField HeaderText="JUDGEMENT">
                                                            <ItemStyle CssClass="ems-nowrap" />
                                                            <ItemTemplate>
                                                                <asp:DropDownList ID="ddlOCAPResult" runat="server" AutoPostBack="False" ValidationGroup="vgFormMain">
                                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                                    <asp:ListItem Value="OK">OK</asp:ListItem>
                                                                    <asp:ListItem Value="NG">NG</asp:ListItem>
                                                                    <asp:ListItem Value="TREATED">TREATED</asp:ListItem>
                                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                                </asp:DropDownList>
                                                                <%if (userData_Position.Text = "OP") Then%>
                                                                <asp:RequiredFieldValidator ID="rfvOCAPResult" runat="server" ControlToValidate="ddlOCAPResult" ErrorMessage="[OCAP] - No Selected Judgement" InitialValue="0" SetFocusOnError="True" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                                <%End If%>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>

                                                        <asp:TemplateField HeaderText="GL REMARKS">
                                                            <ItemStyle CssClass="ems-nowrap" />
                                                            <ItemTemplate>
                                                                <%if (Me.userData_Process.Text = "EDS" Or Me.userData_Process.Text = "CSP" Or Me.userData_Process.Text = "FL" Or Me.userData_Process.Text = "FT" Or Me.userData_Process.Text = "TE") Or (Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP" Or Me.txtReqProc.Text = "FL" Or Me.txtReqProc.Text = "FT" Or Me.txtReqProc.Text = "TE") Then%>
                                                                <asp:DropDownList ID="ddlOCAPRemarks" runat="server" AutoPostBack="False" ValidationGroup="vgFormMain">
                                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                                    <asp:ListItem Value="OK">OK</asp:ListItem>
                                                                    <asp:ListItem Value="NG">NG</asp:ListItem>
                                                                    <asp:ListItem Value="TREATED">TREATED</asp:ListItem>
                                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                                </asp:DropDownList>
                                                                <%if (userData_Position.Text = "GL") Then%>
                                                                <asp:RequiredFieldValidator ID="rfvOCAPRemarks" runat="server" ControlToValidate="ddlOCAPRemarks" ErrorMessage="[OCAP] - No Selected GL Remarks" InitialValue="0" SetFocusOnError="True" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                                                                <%End If%>
                                                                <%Else%>
                                                                <asp:TextBox ID="tbxOCAPRemarks" runat="server" CssClass="css-input100 req-w-500px" />
                                                                <%if (userData_Position.Text = "GL") Then%>
                                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator53" runat="server" ControlToValidate="tbxOCAPRemarks" ErrorMessage="[OCAP] - No Remarks" InitialValue="" SetFocusOnError="True" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                                <%End If%>
                                                                <%End If%>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>

                                                    </Columns>
                                                    <EditRowStyle CssClass="ems-align-center ems-align-middle" />
                                                    <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
                                                    <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
                                                    <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />
                                                </asp:GridView>
                                            </div>
                                        </asp:Panel>
                                    </div>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <asp:Label ID="lblGLComm" runat="server" Text="GL Comment: " Visible="False"></asp:Label>
                                    <asp:TextBox ID="txtGLRemarks" runat="server" Visible="False" CssClass="css-input100" Rows="4" TextMode="MultiLine"></asp:TextBox>
                                </td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpEvidenceMaking" Visible="False">
            <HeaderTemplate>(BEFORE)EVIDENCE MAKING</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlEvidenceMaking" runat="server">
                    <div class="ems-width-100-pct">
                        <table class="css-table">
                            <tr>
                                <td class="css-header">(BEFORE) Evidence Making <% If lblEvidenc_AfterRef.Text = "1" Then %>
                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator283" runat="server" ControlToValidate="BMEvidence_RCount" ErrorMessage="[EM] Incomplete Evidence Making" SetFocusOnError="True" ValidationGroup="vgFormMain" InitialValue="0" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><% End If %>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table>
                                        <tr>
                                            <td colspan="2">
                                                <asp:Panel ID="frmConfirmation" Visible="False" runat="server">
                                                    <asp:Label ID="lblUploadResult" runat="server" />
                                                </asp:Panel>
                                                <asp:TextBox ID="BMEvidence_RCount" runat="server" CssClass="css-nocolor"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td>Category: </td>
                                            <td>
                                                <asp:DropDownList ID="tbxBMEvidence_Category" runat="server" CssClass="css-input90" OnSelectedIndexChanged="tbxBMEvidence_Category_SelectedIndexChanged" AutoPostBack="True">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="PHENOMENON">PHENOMENON</asp:ListItem>
                                                    <asp:ListItem Value="MACHINE COUNTER AND VISUAL BIN">MACHINE COUNTER AND VISUAL BIN</asp:ListItem>
                                                    <asp:ListItem Value="PROGRAM LOADED">PROGRAM LOADED</asp:ListItem>
                                                    <asp:ListItem Value="TEST BOARD">TEST BOARD</asp:ListItem>
                                                    <asp:ListItem Value="TEST CABLE">TEST CABLE</asp:ListItem>
                                                    <asp:ListItem Value="TELEKO EVIDENCE">TELEKO EVIDENCE</asp:ListItem>
                                                    <asp:ListItem Value="OTHER EVIDENCE">OTHER EVIDENCE</asp:ListItem>
                                                    <asp:ListItem Value="QUALITY CHECK">QUALITY CHECK</asp:ListItem>
                                                </asp:DropDownList>

                                            </td>
                                        </tr>

                                        <tr id="tr_Con" runat="server">
                                            <td runat="server">Condition:&nbsp;</td>
                                            <td runat="server">
                                                <asp:DropDownList ID="ddlECondition" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="BEFORE">BEFORE</asp:ListItem>

                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr id="tr_CN" runat="server">
                                            <td runat="server">CN:&nbsp;</td>
                                            <td runat="server">
                                                <asp:DropDownList ID="ddlCN" runat="server" CssClass="css-input90_cn">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="CN1">CN Picture 1</asp:ListItem>
                                                    <asp:ListItem Value="CN2">CN Picture 2</asp:ListItem>
                                                    <asp:ListItem Value="CN3">CN Picture 3</asp:ListItem>
                                                    <asp:ListItem Value="CN4">CN Picture 4</asp:ListItem>
                                                    <asp:ListItem Value="CN5">CN Picture 5</asp:ListItem>
                                                    <asp:ListItem Value="CN6">CN Picture 6</asp:ListItem>
                                                    <asp:ListItem Value="CN7">CN Picture 7</asp:ListItem>
                                                    <asp:ListItem Value="CN8">CN Picture 8</asp:ListItem>
                                                    <asp:ListItem Value="CN9">TESTBOARD CN</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr style="display: none">
                                            <td></td>
                                        </tr>
                                        <tr id="tr_Rem" runat="server">
                                            <td runat="server">Remarks: </td>
                                            <td runat="server">
                                                <asp:TextBox ID="tbxBMEvidence_Desc" runat="server" CssClass="css-input90" />
                                                <br />
                                                <span>Quality Check item (select QUALITY CHECK category):</span>
                                                <asp:TextBox ID="tbxBMEvidence_Title" runat="server" CssClass="css-input90" MaxLength="50" list="qcEvidenceItems"></asp:TextBox>
                                                <datalist id="qcEvidenceItems"><option value="BOX change"></option><option value="TESTER change"></option><% If Me.txtReqProc.Text = "EDS" Then %><option value="Overdrive"></option><% End If %></datalist>
                                                <br /><small>Use BOX change, TESTER change or EDS Overdrive for BEFORE pictures.</small>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Images: </td>
                                            <td>
                                                <table>
                                                    <tr>
                                                        <td>
                                                            <asp:FileUpload ID="oFile" runat="server" /></td>
                                                        <td>
                                                            <asp:CheckBox ID="chbE_NA" runat="server" Text="N/A" onchange="changebtnText()" /></td>
                                                    </tr>
                                                </table>
                                                <asp:HiddenField runat="server" ID="hfBMEvidence_ImgFile" />
                                                <asp:HiddenField runat="server" ID="hfBMEvidence_UploadedBy" />
                                                <asp:HiddenField runat="server" ID="hfBMEvidenceID" />
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">&nbsp;
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">
                                                <asp:Button runat="server" Text="Upload" ID="btnUpload" OnClientClick="return validateEMaking();" CssClass="req-h-26px" />
                                                <asp:Button runat="server" Text="Update" ID="btnUpdateEMaking" Enabled="False" OnClientClick="return validateEMakingUpdate();" />
                                                <asp:Button ID="btnPreview" runat="server" Visible="False" Text="Preview" CssClass="req-h-26px" />
                                                <asp:Button ID="btnEMPrintPDF" runat="server" Text="Print to PDF" />
                                                <asp:Button ID="btnEMPrintExcell" runat="server" OnClick="btnEMPrintExcell_Click" Text="Print to Excel" />
                                            </td>
                                        </tr>
                                    </table>
                                    <br />
                                    <table class="css-table">
                                        <tr>
                                            <td>
                                                <asp:Image ID="imgERequestContent" CssClass="form-control req-w-200px req-h-200px" runat="server" Visible="False" />
                                            </td>
                                        </tr>
                                    </table>
                                    <br />
                                    WAFER NO:&nbsp;<table class="css-table">
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="tbxWaferNo" runat="server" CssClass="css-input20 req-w-20-pct"></asp:TextBox>
                                            </td>
                                        </tr>
                                    </table>
                                    TELEKO CHECKING<table class="css-tablewBorder req-w-50-pct" border="1">
                                        <tr>
                                            <td colspan="2" class="ems-align-center req-w-43-pct">TEST CONDITION</td>
                                            <td colspan="2" class="ems-align-center">
                                                <asp:RadioButtonList ID="rdbDUT" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem Value="SINGLE DUT">SINGLE DUT</asp:ListItem>
                                                    <asp:ListItem>MULTI DUT</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>

                                        </tr>
                                        <tr>
                                            <td class="text-center">DUT #</td>
                                            <td class="text-center req-w-30-pct">SAMPLE IC</td>
                                            <td class="text-center req-w-30-pct">RESULT</td>
                                            <td class="text-center">JUDGEMENT</td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="txtDUTE_1" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                            <td class="ems-align-center">
                                                <asp:DropDownList ID="txtSampleIC1" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                    <asp:ListItem Value="NG"></asp:ListItem>
                                                    <asp:ListItem Value="NO IC"></asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxResult1" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>PASS</asp:ListItem>
                                                    <asp:ListItem>FAIL</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxJudment1" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>OK</asp:ListItem>
                                                    <asp:ListItem>NG</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="txtDUTE_2" runat="server" CssClass="css-input100"></asp:TextBox>
                                            </td>
                                            <td class="ems-align-center">
                                                <asp:DropDownList ID="txtSampleIC2" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                    <asp:ListItem Value="NG"></asp:ListItem>
                                                    <asp:ListItem Value="NO IC"></asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxResult2" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>PASS</asp:ListItem>
                                                    <asp:ListItem>FAIL</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxJudment2" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>OK</asp:ListItem>
                                                    <asp:ListItem>NG</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="txtDUTE_3" runat="server" CssClass="css-input100"></asp:TextBox>
                                            </td>
                                            <td class="ems-align-center">
                                                <asp:DropDownList ID="txtSampleIC3" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                    <asp:ListItem Value="NG"></asp:ListItem>
                                                    <asp:ListItem Value="NO IC"></asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxResult3" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>PASS</asp:ListItem>
                                                    <asp:ListItem>FAIL</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxJudment3" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>OK</asp:ListItem>
                                                    <asp:ListItem>NG</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="txtDUTE_4" runat="server" CssClass="css-input100"></asp:TextBox>
                                            </td>
                                            <td class="ems-align-center">
                                                <asp:DropDownList ID="txtSampleIC4" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                    <asp:ListItem Value="NG"></asp:ListItem>
                                                    <asp:ListItem Value="NO IC"></asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxResult4" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>PASS</asp:ListItem>
                                                    <asp:ListItem>FAIL</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxJudment4" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>OK</asp:ListItem>
                                                    <asp:ListItem>NG</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="txtDUTE_5" runat="server" CssClass="css-input100"></asp:TextBox>
                                            </td>
                                            <td class="ems-align-center">
                                                <asp:DropDownList ID="txtSampleIC5" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                    <asp:ListItem Value="NG"></asp:ListItem>
                                                    <asp:ListItem Value="NO IC"></asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxResult5" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>PASS</asp:ListItem>
                                                    <asp:ListItem>FAIL</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                            <td>
                                                <asp:RadioButtonList ID="tbxJudment5" runat="server" RepeatDirection="Horizontal" CssClass="ems-width-100-pct">
                                                    <asp:ListItem>OK</asp:ListItem>
                                                    <asp:ListItem>NG</asp:ListItem>
                                                </asp:RadioButtonList>
                                            </td>
                                        </tr>
                                    </table>

                                    <br />
                                    TELEKO Print-out or Manual TELEKO evidence<div class="req-text-left">
                                        <asp:Panel ID="Panel1" runat="server" ScrollBars="Horizontal" CssClass="req-w-30-pct ems-align-center">
                                            <div class="req-text-left">
                                                <asp:GridView ID="GridView5" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid ems-grid-no-right-margin" DataKeyNames="BMEvidenceID" PageSize="30">
                                                    <Columns>
                                                        <asp:TemplateField ShowHeader="False">
                                                            <ItemTemplate>
                                                                <asp:LinkButton ID="LinkButton1" runat="server" CommandName="_Delete" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>' OnClientClick="return confirm('Are you sure you want to Delete this entry?');">DELETE </asp:LinkButton>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>

                                                        <asp:TemplateField HeaderText="IMAGE">
                                                            <ItemTemplate>
                                                                <asp:ImageButton ID="TelkoImage1" runat="server" CommandName="ZoomImage" CommandArgument='<%# Eval("TelekoEvidence") %>' ImageUrl='<%# Eval("TelekoEvidence") %>' CssClass="req-h-64px ems-border-width-1 ems-border-style-solid req-border-color-lightgray req-w-64px" />
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:BoundField DataField="Condition" HeaderText="CONDITION" />

                                                    </Columns>

                                                    <EditRowStyle CssClass="ems-align-center ems-align-middle" />
                                                    <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
                                                    <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
                                                    <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />
                                                </asp:GridView>
                                            </div>
                                        </asp:Panel>
                                    </div>
                                    <br />
                                    Ideas. Suggestions / Proposed Countermeasures:
                                            <table class="css-table">
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="tbxIdeas" runat="server" TextMode="MultiLine" Rows="5" CssClass="ems-width-100-pct"></asp:TextBox>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Remarks:</td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        <% If lblBMStatusID.Text = "3" Then %>
                                                        <asp:RequiredFieldValidator ID="RequiredFieldValidator27" runat="server" ControlToValidate="tbxRemarks" ErrorMessage="[EM] - No Remarks" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                        <% End If %>
                                                        <asp:TextBox ID="tbxRemarks" runat="server" Rows="5" TextMode="MultiLine" CssClass="ems-width-100-pct"></asp:TextBox>
                                                    </td>
                                                </tr>
                                            </table>
                                    <br />
                                </td>
                            </tr>
                            <tr>
                                <td>EVIDENCE IMAGE (BEFORE)</td>
                            </tr>
                            <tr>
                                <td>
                                    <div class="req-text-left">
                                        <asp:Panel ID="Panel5" runat="server" ScrollBars="Horizontal" CssClass="ems-width-100-pct ems-align-center">
                                            <div class="req-text-left">
                                                <asp:GridView ID="GridView2" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid ems-grid-no-right-margin" DataKeyNames="BMEvidenceID" OnRowDeleting="PendingRecordsGridview2_RowDeleting" OnRowCommand="GridView2_RowCommand" PageSize="30">
                                                    <Columns>
                                                        <asp:TemplateField ShowHeader="False">
                                                            <ItemTemplate>
                                                                <asp:LinkButton ID="LinkButton2" runat="server" CommandName="Select" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>'>EDIT </asp:LinkButton>
                                                                <asp:Label runat="server" Text=" | "></asp:Label>
                                                                <asp:LinkButton ID="LinkButton1" runat="server" CommandName="Delete" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>' OnClientClick="return confirm('Are you sure you want to Delete this entry?');">DELETE </asp:LinkButton>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:BoundField DataField="BMEvidence_Title" HeaderText="ITEM">
                                                            <HeaderStyle CssClass="ems-wrap" />
                                                            <ItemStyle CssClass="ems-wrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMEvidence_Desc" HeaderText="REMARKS">
                                                            <HeaderStyle CssClass="ems-align-center ems-wrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-wrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMEvidence_Category" HeaderText="CATEGORY">
                                                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="Condition" HeaderText="CONDITION" />
                                                        <asp:BoundField DataField="CN" HeaderText="CN" Visible="False" />
                                                        <asp:BoundField DataField="BMEvidence_DateTime" HeaderText="DATE/TIME">
                                                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMEvidence_UploadedBy" HeaderText="UPLOADED BY">
                                                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                                        </asp:BoundField>

                                                        <asp:TemplateField HeaderText="IMAGE">
                                                            <ItemTemplate>
                                                                <asp:ImageButton ID="Image1" runat="server" CommandName="ZoomImage" CommandArgument='<%# Eval("BMEvidence_ImgFile") %>' ImageUrl='<%# Eval("BMEvidence_ImgFile") %>' CssClass="req-h-64px ems-border-width-1 ems-border-style-solid req-border-color-lightgray req-w-64px" />

                                                            </ItemTemplate>
                                                        </asp:TemplateField>

                                                    </Columns>
                                                    <EditRowStyle CssClass="ems-align-center ems-align-middle" />
                                                    <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
                                                    <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
                                                    <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />
                                                </asp:GridView>
                                            </div>
                                        </asp:Panel>
                                    </div>
                                </td>
                            </tr>

                            <tr>
                                <td>&nbsp</td>
                            </tr>



                            <tr>
                                <td></td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel2" ID="tpDetailsofPM" Visible="False">
            <HeaderTemplate>DETAILS OF T.E</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlDetailsofPM" runat="server">
                    <div>
                        <table class="ems-width-100-pct">
                            <tr>
                                <td class="css-header">MAINTENANCE CONTENT</td>
                            </tr>
                            <tr>
                                <td class="ems-width-100-pct">
                                    <table class="ems-width-100-pct">
                                        <tr>
                                            <td class="css-td20percent">TE RECEIVED: </td>
                                            <td>
                                                <asp:TextBox ID="tbxTEReceived" runat="server" CssClass="css-input50"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td class="css-td20percent">
                                                <asp:Label runat="server" ID="lblDropIC">DROP IC CHECK BEFORE WORK:</asp:Label>
                                                <asp:RequiredFieldValidator ID="rfvPMCategory1" runat="server" ControlToValidate="tbxDropICCheck" ErrorMessage="[DETAILS OF T.E] - No Drop IC Check Before Work" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxDropICCheck" runat="server" CssClass="css-input50" onchange="DropIC();"></asp:TextBox>
                                                &nbsp;<asp:Label runat="server" ID="lblDropICpcs">pcs.</asp:Label>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
                                                <asp:Label runat="server" ID="lblDropICifyes">IF YES, TREATED BY:</asp:Label>
                                                <asp:TextBox ID="tbxDropICTreatedBy" runat="server" CssClass="css-input10 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style11">REQUESTED TEST NO. NG<asp:RequiredFieldValidator ID="rfvPMCategory0" runat="server" ControlToValidate="tbxReqTestNoNG" ErrorMessage="[DETAILS OF T.E] - No Reuqest Test No NG" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td class="auto-style12">
                                                <asp:TextBox ID="tbxReqTestNoNG" runat="server" CssClass="css-input50"></asp:TextBox>
                                            </td>
                                        </tr>




                                    </table>

                                    <%if (Me.txtReqProc.Text = "EDS")  %>




                                    <table class="css-tablewBorder req-pad-1px req-w-40-pct req-float-left req-mr-70px" border="1">
                                        <tr id="Tabletest1" runat="server">
                                            <td class="auto-style34" runat="server"><strong>ADDRESS</strong>&nbsp;</td>
                                            <td class="auto-style9 ems-width-150" runat="server"><strong>X</strong></td>
                                            <td class="auto-style9 ems-width-150" runat="server"><strong>Y</strong></td>
                                        </tr>
                                        <tr id="Tabletest2" runat="server">
                                            <td class="auto-style11 req-w-32-pct" runat="server">STOP Address 

                                                <%If (Me.lblBMStatusID.Text = "3") Then %>

                                                <asp:RequiredFieldValidator ID="rfvStoAdX" ControlToValidate="tbxStoAdY" runat="server" ErrorMessage="[DETAILS OF T.E] - No STOP Address X" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <asp:RequiredFieldValidator ID="rfvStoAdY" ControlToValidate="tbxStoAdY" runat="server" ErrorMessage="[DETAILS OF T.E] - No STOP Address Y" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                                                <%End If %>

                                            </td>
                                            <td class="auto-style9 ems-align-middle" runat="server">
                                                <asp:TextBox ID="tbxStoAdX" runat="server" CssClass="css-input20 ems-width-150"></asp:TextBox>
                                            </td>
                                            <td class="auto-style9 ems-align-middle" runat="server">
                                                <asp:TextBox ID="tbxStoAdY" runat="server" CssClass="css-input20 ems-width-150"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr id="Tabletest3" runat="server">
                                            <td class="auto-style33" runat="server">TE Confirm Before Work

                                                  <%If (Me.lblBMStatusID.Text = "3") Then %>

                                                <asp:RequiredFieldValidator ID="rfvTEX" ControlToValidate="tbxTEX" runat="server" ErrorMessage="[DETAILS OF T.E] - No TE Confirm Before Work X" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <asp:RequiredFieldValidator ID="rfvTEY" ControlToValidate="tbxTEY" runat="server" ErrorMessage="[DETAILS OF T.E] - No TE Confirm Before Work Y" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                                                <%End If %>
                                            </td>
                                            <td class="auto-style9 ems-align-middle" runat="server">
                                                <asp:TextBox ID="tbxTEX" runat="server" CssClass="css-input20 ems-width-150"></asp:TextBox>
                                            </td>
                                            <td class="auto-style9 ems-align-middle" runat="server">
                                                <asp:TextBox ID="tbxTEY" runat="server" CssClass="css-input20 ems-width-150"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr id="Tabletest4" runat="server">
                                            <td class="auto-style11" runat="server">PD GL Confirm After TE
                                                <%If (Me.lblBMStatusID.Text = "4") Then %>
                                                <asp:RequiredFieldValidator ID="rfvPDGLX" ControlToValidate="tbxPDGLX" runat="server" ErrorMessage="[DETAILS OF T.E] - No PD GL Confirm After TE X" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <asp:RequiredFieldValidator ID="rfvPDGLY" ControlToValidate="tbxPDGLY" runat="server" ErrorMessage="[DETAILS OF T.E] - No PD GL Confirm After TE Y" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <% End If %>
                                            </td>
                                            <td class="auto-style9 ems-align-middle" runat="server">
                                                <asp:TextBox ID="tbxPDGLX" runat="server" CssClass="css-input20 ems-width-150"></asp:TextBox>
                                            </td>
                                            <td class="auto-style9 ems-align-middle" runat="server">
                                                <asp:TextBox ID="tbxPDGLY" runat="server" CssClass="css-input20 ems-width-150"></asp:TextBox>
                                            </td>
                                        </tr>

                                    </table>
                                    <table class="css-tablewBorder req-pad-0 req-w-25-pct req-float-left req-ml-70px">
                                        <tr id="Tabletest5" runat="server">
                                            <td runat="server">
                                                <asp:Image ID="Image2" runat="server" ImageUrl="~/Assets/Images/wafermap.JPG" /></td>
                                        </tr>
                                        <tr id="Tabletest6" runat="server">
                                            <td class="auto-style11" colspan="2" runat="server">
                                                <span class="auto-style11 ems-align-middle">
                                                    <asp:Label ID="lblAnswer" runat="server" CssClass="ems-weight-bold">Answer:&nbsp;</asp:Label>

                                                    <%If (Me.lblBMStatusID.Text = "3") Then %>


                                                    <asp:RequiredFieldValidator ID="rfvWaferMapA" ControlToValidate="tbxWaferMapA" runat="server" ErrorMessage="[DETAILS OF T.E] - No Answer On Wafer Map" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                    <% End If %>
                                                    <asp:TextBox ID="tbxWaferMapA" runat="server" CssClass="css-input20 ems-width-70"></asp:TextBox>&emsp;&emsp;&emsp;&emsp;
                                                </span>
                                                <span class="auto-style11 ems-align-middle">
                                                    <asp:Label ID="lblNumberOfDut" runat="server" CssClass="ems-weight-bold">Number Of Dut:&nbsp;</asp:Label>
                                                    <%If (Me.lblBMStatusID.Text = "3") Then %>
                                                    <asp:RequiredFieldValidator ID="rfvWaferMapNOD" ControlToValidate="tbxWaferMapNOD" runat="server" ErrorMessage="[DETAILS OF T.E] - No Number of DUT On Wafer Map" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                    <% End If %>
                                                    <asp:TextBox ID="tbxWaferMapNOD" runat="server" CssClass="css-input20 ems-width-70"></asp:TextBox>
                                                </span>
                                            </td>
                                        </tr>
                                    </table>
                                    <%End If %>
                                    <br>
                                    <br />
                                </td>
                            </tr>
                            <tr class="req-h-10px">
                                <td></td>
                            </tr>
                            <tr>

                                <td class="css-header" colspan="5">ANDON</td>
                            </tr>
                            <tr>
                                <td>
                                    <table class="req-pad-1px req-w-30-pct">
                                        <tr>
                                            <td>Person In-Charge of Repair
                                                <%If userData_Position.Text = "TE" And lblBMStatusID.Text = "3" Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator236" runat="server" ControlToValidate="rdbGLAndon" ErrorMessage="[DETAISL OF T.E] - No Selected Person In-Charge of Repair" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <%End If %></td>
                                            <td>


                                                <asp:RadioButtonList ID="rdbGLAndon" runat="server" RepeatDirection="Horizontal" Enabled="True">
                                                    <asp:ListItem>YES</asp:ListItem>
                                                    <asp:ListItem>NO</asp:ListItem>
                                                </asp:RadioButtonList>


                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr class="req-h-10px">
                                <td></td>
                            </tr>
                            <tr>
                                <td>
                                    <div>
                                        <table id="tblDataHandlerCount" runat="server" class="css-tablewBorder60" border="1">
                                            <tr runat="server">
                                                <td runat="server">
                                                    <table class="css-tablewBorder" border="1">
                                                        <tr>
                                                            <td colspan="7" class="css-header">DATA HANDLER COUNT AFTER WORK</td>
                                                        </tr>
                                                        <tr class="req-pad-1px">
                                                            <td class="ems-align-center req-w-5-pct">#</td>
                                                            <td class="ems-align-center req-w-12-pct">CREATED BY</td>
                                                            <td class="ems-align-center req-w-10-pct">PASS</td>
                                                            <td class="ems-align-center req-w-10-pct">FAIL</td>
                                                            <td class="ems-align-center req-w-10-pct">TOTAL</td>
                                                            <td class="ems-align-center req-w-10-pct">TE VISUAL</td>
                                                            <td class="ems-align-center req-w-13-pct">CONFIRMED BY 
                                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then %>
                                                                <asp:RequiredFieldValidator ID="QualityReqFLV01" runat="server" ControlToValidate="tbxE1" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 1" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD2.Text <> "0") Then %>
                                                                <asp:RequiredFieldValidator ID="QualityReqFLV02" runat="server" ControlToValidate="tbxE2" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 2" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD3.Text <> "0") Then %>
                                                                <asp:RequiredFieldValidator ID="QualityReqFLV03" runat="server" ControlToValidate="tbxE3" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 3" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD4.Text <> "0") Then %>
                                                                <asp:RequiredFieldValidator ID="QualityReqFLV04" runat="server" ControlToValidate="tbxE4" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 4" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD5.Text <> "0") Then %>
                                                                <asp:RequiredFieldValidator ID="QualityReqFLV05" runat="server" ControlToValidate="tbxE5" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 5" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                            </td>
                                                        </tr>
                                                        <tr class="req-pad-1px">
                                                            <td class="ems-align-center">AFTER
                                                            </td>
                                                            <td>
                                                                <asp:TextBox ID="tbxA1" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                                            </td>
                                                            <td colspan="4" class="req-items-center ems-align-center">

                                                                <asp:TextBox ID="TextBox3" runat="server" CssClass="css-input100 ems-border-style-solid ems-text-danger ems-align-center ems-width-100-pct" ReadOnly="True" Text="See attach Picture Evidence"></asp:TextBox>
                                                                <asp:TextBox ID="tbxB1" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('1');" ReadOnly="True"></asp:TextBox>


                                                                <asp:TextBox ID="tbxC1" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('1');" ReadOnly="True"></asp:TextBox>

                                                                <asp:TextBox ID="tbxD1" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onkeypress="return false"></asp:TextBox>

                                                                <asp:TextBox ID="tbxV1" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" ReadOnly="True"></asp:TextBox>
                                                            </td>
                                                            <td>
                                                                <asp:TextBox ID="tbxE1" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                                <asp:Button ID="btnOKTE1" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                                            </td>
                                                        </tr>
                                                        <tr style="visibility: collapse">
                                                            <td class="ems-align-center">TE 2</td>
                                                            <td>
                                                                <asp:TextBox ID="tbxA2" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox></td>
                                                </td>
                                                <td colspan="4" runat="server" class="req-items-center ems-align-center">
                                                    <asp:TextBox ID="TextBox4" runat="server" CssClass="css-input100 ems-border-style-solid ems-text-danger ems-align-center ems-width-100-pct" ReadOnly="True" Text="See attach Picture Evidence"></asp:TextBox>
                                                    <asp:TextBox ID="tbxB2" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('2');" ReadOnly="True"></asp:TextBox>

                                                    <asp:TextBox ID="tbxC2" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('2');" ReadOnly="True"></asp:TextBox>

                                                    <asp:TextBox ID="tbxD2" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onkeypress="return false"></asp:TextBox>

                                                    <asp:TextBox ID="tbxV2" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" ReadOnly="True"></asp:TextBox>
                                                </td>
                                                <td runat="server">
                                                    <asp:TextBox ID="tbxE2" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                    <asp:Button ID="btnOKTE2" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                                </td>
                                            </tr>
                                            <tr style="visibility: collapse" runat="server">
                                                <td runat="server" class="ems-align-center">TE 3</td>
                                                <td runat="server">
                                                    <asp:TextBox ID="tbxA3" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>

                                                </td>
                                                <td colspan="4" runat="server" class="req-items-center ems-align-center">
                                                    <asp:TextBox ID="TextBox5" runat="server" CssClass="css-input100 ems-border-style-solid ems-text-danger ems-align-center ems-width-100-pct" ReadOnly="True" Text="See attach Picture Evidence"></asp:TextBox>

                                                    <asp:TextBox ID="tbxB3" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('3');" ReadOnly="True"></asp:TextBox>
                                                    <asp:TextBox ID="tbxC3" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('3');" ReadOnly="True"></asp:TextBox>
                                                    <asp:TextBox ID="tbxD3" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onkeypress="return false"></asp:TextBox>
                                                    <asp:TextBox ID="tbxV3" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" ReadOnly="True"></asp:TextBox>

                                                </td>
                                                <td runat="server">
                                                    <asp:TextBox ID="tbxE3" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                    <asp:Button ID="btnOKTE3" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                                </td>
                                            </tr>
                                            <tr style="visibility: collapse" runat="server">
                                                <td runat="server" class="ems-align-center">TE 4</td>
                                                <td runat="server">
                                                    <asp:TextBox ID="tbxA4" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>

                                                </td>
                                                <td colspan="4" runat="server" class="req-items-center ems-align-center">
                                                    <asp:TextBox ID="TextBox6" runat="server" CssClass="css-input100 ems-border-style-solid ems-text-danger ems-align-center ems-width-100-pct" ReadOnly="True" Text="See attach Picture Evidence"></asp:TextBox>

                                                    <asp:TextBox ID="tbxB4" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('4');" ReadOnly="True"></asp:TextBox>
                                                    <asp:TextBox ID="tbxC4" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('4');" ReadOnly="True"></asp:TextBox>
                                                    <asp:TextBox ID="tbxD4" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onkeypress="return false"></asp:TextBox>
                                                    <asp:TextBox ID="tbxV4" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" ReadOnly="True"></asp:TextBox></td>
                                                <td runat="server">
                                                    <asp:TextBox ID="tbxE4" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                    <asp:Button ID="btnOKTE4" runat="server" CssClass="btnRoundRad req-border-color-white req-color-hex-666666 req-w-53px" Text="OK" Enabled="False" EnableTheming="True" />
                                                </td>
                                            </tr>
                                            <tr style="visibility: collapse" runat="server">
                                                <td runat="server" class="ems-align-center">TE 5</td>
                                                <td runat="server">
                                                    <asp:TextBox ID="tbxA5" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                                </td>
                                                <td colspan="4" runat="server" class="req-items-center ems-align-center">
                                                    <asp:TextBox ID="TextBox7" runat="server" CssClass="css-input100 ems-border-style-solid ems-text-danger ems-align-center ems-width-100-pct" ReadOnly="True" Text="See attach Picture Evidence"></asp:TextBox>
                                                    <asp:TextBox ID="tbxB5" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('5');" ReadOnly="True"></asp:TextBox>
                                                    <asp:TextBox ID="tbxC5" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onchange="ComputeTotalQty_DH('5');" ReadOnly="True"></asp:TextBox>
                                                    <asp:TextBox ID="tbxD5" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" onkeypress="return false"></asp:TextBox>
                                                    <asp:TextBox ID="tbxV5" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9" Text="0" Visible="False" ReadOnly="True"></asp:TextBox>
                                                </td>
                                                <td runat="server">
                                                    <asp:TextBox ID="tbxE5" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                    <asp:Button ID="btnOKTE5" runat="server" CssClass="btnRoundRad req-border-color-white req-color-hex-666666 req-w-53px" Text="OK" Enabled="False" EnableTheming="True" />
                                                </td>
                                            </tr>
                                        </table>
                                </td>
                            </tr>

                        </table>
                        <br />
                        <table id="tblTESample" runat="server" class="auto-style31">
                            <tr runat="server">

                                <td class="css-header" colspan="2" runat="server">TE use sample ( account all NG and Untested sample )</td>

                            </tr>
                            <tr runat="server">
                                <td colspan="2" runat="server">
                                    <table class="css-tablewBorder" border="1">
                                        <tr>
                                            <td class="ems-align-center req-w-5-pct">#</td>
                                            <td class="ems-align-center req-w-12-pct">ITEM</td>
                                            <td class="ems-align-center req-w-10-pct">NG</td>
                                            <td class="ems-align-center req-w-10-pct">UNTESTED</td>
                                            <td class="ems-align-center req-w-10-pct">TTL TE VISUAL</td>
                                            <td class="ems-align-center req-w-10-pct">TE INCHARGE</td>
                                            <td class="ems-align-center req-w-13-pct">CONFIRMED BY
                                                        <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxLotSampleConfirmation1.Text <> "") Then %>
                                                <asp:RequiredFieldValidator ID="RFieldValidator52" runat="server" ControlToValidate="tbxNGU1" ErrorMessage="[Details of T.E] - Total NG & Untested Sample GL Confirmed is Empty 1" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxLotSampleConfirmation2.Text <> "") Then %>
                                                <asp:RequiredFieldValidator ID="RFieldValidator53" runat="server" ControlToValidate="tbxNGU2" ErrorMessage="[Details of T.E] - Total NG & Untested Sample GL Confirmed is Empty 2" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxLotSampleConfirmation3.Text <> "") Then %>
                                                <asp:RequiredFieldValidator ID="RFieldValidator57" runat="server" ControlToValidate="tbxNGU3" ErrorMessage="[Details of T.E] - Total NG & Untested Sample GL Confirmed is Empty 3" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxLotSampleConfirmation4.Text <> "") Then %>
                                                <asp:RequiredFieldValidator ID="RFieldValidator63" runat="server" ControlToValidate="tbxNGU4" ErrorMessage="[Details of T.E] - Total NG & Untested Sample GL Confirmed is Empty 4" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxLotSampleConfirmation5.Text <> "") Then %>
                                                <asp:RequiredFieldValidator ID="RFieldValidator65" runat="server" ControlToValidate="tbxNGU5" ErrorMessage="[Details of T.E] - Total NG & Untested Sample GL Confirmed is Empty 5" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="ems-align-center">TE 1<asp:RequiredFieldValidator ID="RequiredFieldValidator13" runat="server" ControlToValidate="tbxLotSampleTTL1" ErrorMessage="[Details of T.E] - No Total Quantity - TE Used Quantity " SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td rowspan="5" class="ems-align-center">LOT SAMPLE USE QTY<asp:TextBox ID="txtCT12" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleNG1" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('1');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender18" runat="server" TargetControlID="tbxLotSampleNG1" FilterType="Numbers" BehaviorID="filter_tbxLotSampleNG1" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleUntested1" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('1');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender19" runat="server" TargetControlID="tbxLotSampleUntested1" FilterType="Numbers" BehaviorID="filter_tbxLotSampleUntested1" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleTTL1" runat="server" onkeydown="return false;" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>

                                            <td>
                                                <asp:TextBox ID="tbxLotSampleConfirmation1" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>

                                            <td>
                                                <asp:TextBox ID="tbxNGU1" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                <asp:Button ID="btnConOK1" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="ems-align-center">TE 2&nbsp</td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleNG2" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('2');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender6" runat="server" TargetControlID="tbxLotSampleNG2" FilterType="Numbers" BehaviorID="filter_tbxLotSampleNG2" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleUntested2" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('2');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender7" runat="server" TargetControlID="tbxLotSampleUntested2" FilterType="Numbers" BehaviorID="filter_tbxLotSampleUntested2" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleTTL2" runat="server" onkeydown="return false;" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleConfirmation2" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxNGU2" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                <asp:Button ID="btnConOK2" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="ems-align-center">TE 3&nbsp</td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleNG3" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('3');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender22" runat="server" TargetControlID="tbxLotSampleNG3" FilterType="Numbers" BehaviorID="filter_tbxLotSampleNG3" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleUntested3" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('3');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender23" runat="server" TargetControlID="tbxLotSampleUntested3" FilterType="Numbers" BehaviorID="filter_tbxLotSampleUntested3" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleTTL3" runat="server" onkeydown="return false;" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleConfirmation3" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxNGU3" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                <asp:Button ID="btnConOK3" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="ems-align-center">TE 4&nbsp</td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleNG4" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('4');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender24" runat="server" TargetControlID="tbxLotSampleNG4" FilterType="Numbers" BehaviorID="filter_tbxLotSampleNG4" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleUntested4" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('4');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender25" runat="server" TargetControlID="tbxLotSampleUntested4" FilterType="Numbers" BehaviorID="filter_tbxLotSampleUntested4" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleTTL4" runat="server" onkeydown="return false;" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleConfirmation4" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxNGU4" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                <asp:Button ID="btnConOK4" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="ems-align-center">TE 5&nbsp</td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleNG5" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('5');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender26" runat="server" TargetControlID="tbxLotSampleNG5" FilterType="Numbers" BehaviorID="filter_tbxLotSampleNG5" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleUntested5" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('5');"></asp:TextBox>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender27" runat="server" TargetControlID="tbxLotSampleUntested5" FilterType="Numbers" BehaviorID="filter_tbxLotSampleUntested5" />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleTTL5" runat="server" onkeydown="return false;" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxLotSampleConfirmation5" runat="server" CssClass="css-input100 req-bg-hex-f9f9f9"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxNGU5" runat="server" CssClass="css-input50 req-bg-hex-f9f9f9"></asp:TextBox>
                                                <asp:Button ID="btnConOK5" runat="server" Text="OK" CssClass="btnRoundRad req-w-53px req-border-color-white req-color-hex-666666" Enabled="False" EnableTheming="True" />
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr runat="server">
                                <td class="auto-style16" runat="server">* Mittomonai Claim, GOOD/NG Mix countermeasure.<br />
                                    * Use lot samples must be put on VISUAL BIN.<br />
                                    * Both TE and PD need to countercheck declared qty.</td>
                            </tr>
                        </table>
                        <br />
                        </td>
                            </tr>
                            <tr>
                                <td class="css-header" colspan="5">CHECK ITEMS</td>
                            </tr>
                        <tr>
                            <td>
                                <table class="css-tablewBorder req-pad-1px req-w-80-pct" border="1">
                                    <tr>
                                        <td class="auto-style8" colspan="3"><strong>ITEMS</strong></td>
                                        <td class="auto-style9"><strong>DATA</strong></td>
                                        <td class="auto-style9"><strong>IN-CHARGE</strong></td>
                                    </tr>
                                    <tr>
                                        <td class="ems-height-30 req-w-25-pct">LOT (UNTESTED or NG) SAMPLE
                                            <asp:RequiredFieldValidator ID="rfvPMCategory15" runat="server" ControlToValidate="txtCT1" ErrorMessage="[Details of T.E] - No Lot NG Sample" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT1" runat="server" CssClass="css-nocolor req-w-5px" onchange="getTENo('1');"></asp:TextBox>
                                        </td>
                                        <td class="text-center req-w-20-pct">HI -</td>
                                        <td class="text-center req-w-20-pct">

                                            <asp:TextBox ID="tbxCI_B1" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('1');"></asp:TextBox>

                                        </td>
                                        <td class="text-center req-w-20-pct">

                                            <asp:TextBox ID="tbxCI_C1" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('1');"></asp:TextBox>
                                        </td>
                                        <td class="text-center req-w-20-pct">

                                            <asp:TextBox ID="tbxCI_D1" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="ems-height-30">
                                            <asp:Label runat="server" ID="lblKeepSample">GOLDEN SAMPLE</asp:Label><asp:RequiredFieldValidator ID="rfvPMCategory2" runat="server" ControlToValidate="txtCT2" ErrorMessage="[Details of T.E] - No Keep Sample" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                                            <asp:TextBox ID="txtCT2" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center">LO -</td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_B2" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('2');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C2" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('2');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D2" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style8"></td>
                                        <td class="auto-style9">FROM</td>
                                        <td class="auto-style9">TO</td>
                                        <td class="auto-style8">&nbsp;</td>
                                        <td class="auto-style8">&nbsp;</td>
                                    </tr>
                                    <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                    <tr>
                                        <td class="ems-height-30">MACHINE ALIGNMENT ADJ<asp:TextBox ID="txtCT19" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_A19" runat="server" CssClass="css-combobox80" onchange="getTENo('19');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_B19" runat="server" CssClass="css-combobox80" onchange="getTENo('19');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C19" runat="server" CssClass="css-combobox80" onchange="getTENo('19');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D19" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <%End If%>
                                    <tr>
                                        <td class="ems-height-30">TESTER CHANNEL CHANGE(For Checking)<asp:RequiredFieldValidator ID="rfvPMCategory4" runat="server" ControlToValidate="txtCT3" ErrorMessage="[Details of T.E]  - Tester Channel Change" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT3" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_A3" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('3');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_B3" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('3');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C3" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('3');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D3" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="ems-height-30">TEST BOARD/BOX CHANGE(For Checking)<asp:RequiredFieldValidator ID="rfvPMCategory5" runat="server" ControlToValidate="txtCT4" ErrorMessage="[Details of T.E] - No Box Change" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT4" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_A4" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('4');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_B4" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('4');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C4" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('4');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D4" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="ems-height-30">OPTION CHANGE(For Checking)<asp:RequiredFieldValidator ID="rfvPMCategory6" runat="server" ControlToValidate="txtCT5" ErrorMessage="[Details of T.E] - Option Change" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT5" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_A5" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('5');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_B5" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('5');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C5" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('5');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D5" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="ems-height-30">TESTER CHANGE(For Checking)<asp:RequiredFieldValidator ID="rfvPMCategory7" runat="server" ControlToValidate="txtCT6" ErrorMessage="[Details of T.E] - No Tester Change" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT6" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_A6" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('6');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_B6" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('6');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C6" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('6');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D6" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="ems-height-30">
                                            <asp:Label runat="server" ID="lblFinalData">FINAL DATA: GOLDEN SAMPLE</asp:Label><asp:RequiredFieldValidator ID="rfvPMCategory8" runat="server" ControlToValidate="txtCT7" ErrorMessage="[Details of T.E] - No Final Data Keep Sample" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT7" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center" colspan="2">
                                            <asp:TextBox ID="tbxCI_A7" Visible="False" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('7');"></asp:TextBox>
                                            <asp:TextBox ID="tbxCI_B7" Visible="False" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('7');"></asp:TextBox>
                                        </td>

                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C7" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('7');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D7" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style13" colspan="3">
                                            <span class="auto-style20">
                                                <asp:Label runat="server" ID="lblLotGood">LOT (UNTESTED or NG) SAMPLE</asp:Label><br />
                                            </span><span class="auto-style17 req-color-hex-cc0000">* NEVER use lot sample from GOOD tray/tube (MITTOMONAI claim)<asp:RequiredFieldValidator ID="rfvPMCategory14" runat="server" ControlToValidate="txtCT8" ErrorMessage="[Details of T.E] - No Lot Good" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <asp:TextBox ID="txtCT8" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox></span></td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C8" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('8');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D8" runat="server" CssClass="css-combobox80 req-bg-hex-f9f9f9" onkeydown="return false"></asp:TextBox>
                                        </td>
                                    </tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td></td>
                        </tr>
                        <tr>
                            <td class="css-header" colspan="5">ADJUSTMENT RECORD</td>
                            <tr>
                                <td>
                                    <table border="1" class="css-tablewBorder req-w-80-pct">
                                        <tr>
                                            <td class="auto-style10">&nbsp;</td>
                                            <td class="auto-style10">N/A</td>
                                            <td class="text-center">&nbsp;</td>
                                            <td class="text-center">SPECS</td>
                                            <td class="text-center">BEFORE</td>
                                            <td class="text-center">AFTER</td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style10">VR CHECK:</td>
                                            <td class="auto-style10">&nbsp;</td>
                                            <td class="text-center">VR<asp:TextBox ID="VR_Number1" runat="server" CssClass="vrStyle req-w-25px" MaxLength="2" onchange="CheckIfValidVRNumber('<%=VR_Number1.ClientID%>', '<%=txtCT9.ClientID%>')"></asp:TextBox>
                                                <asp:RequiredFieldValidator ID="rfvPMCategory9" runat="server" ControlToValidate="txtCT9" ErrorMessage="[Details of T.E] - Incomplete VR1" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <asp:TextBox ID="txtCT9" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxSpecs1" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('1');"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxARBefore1" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('1');"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxARAfter1" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('1');"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style10"></td>
											 <td class="auto-style10"><asp:CheckBox ID="CheckBox2" runat="server" AutoPostBack="True" /></td>
                                            <td class="text-center">VR<asp:TextBox ID="VR_Number2" runat="server" CssClass="vrStyle req-w-25px" MaxLength="2" onchange="CheckIfValidVRNumber('<%=VR_Number2.ClientID%>', '<%=txtCT10.ClientID%>')"></asp:TextBox>
                                                <asp:RequiredFieldValidator ID="rfvPMCategory10" runat="server" ControlToValidate="txtCT10" ErrorMessage="[Details of T.E] - Incomplete VR 2" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <asp:TextBox ID="txtCT10" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxSpecs2" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('2');"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxARBefore2" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('2');"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxARAfter2" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('2');"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style10"></td>
  											<td class="auto-style10"><asp:CheckBox ID="CheckBox3" runat="server" AutoPostBack="True" /></td>
                                            <td class="text-center">VR<asp:TextBox ID="VR_Number3" runat="server" CssClass="vrStyle req-w-25px" MaxLength="2" onchange="CheckIfValidVRNumber('<%=VR_Number3.ClientID%>', '<%=txtCT11.ClientID%>')"></asp:TextBox>
                                                <asp:RequiredFieldValidator ID="rfvPMCategory11" runat="server" ControlToValidate="txtCT11" ErrorMessage="[Details of T.E] - Incomplete VR 3" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <asp:TextBox ID="txtCT11" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxSpecs3" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('3');"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxARBefore3" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('3');"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <asp:TextBox ID="tbxARAfter3" runat="server" MaxLength="4" CssClass="css-combobox80" onchange="CheckInput_AR('3');"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style14" colspan="3">*Don’t adjust volume if no specified value in schematic diagram<br />
                                                *If no specified value in schematic diagram, trigger ANDON.</td>
                                            <td class="text-center">&nbsp;</td>
                                            <td class="text-center">&nbsp;</td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td></td>
                            </tr>
                        </tr>
                        <tr>
                            <td></td>
                        </tr>

                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel22" ID="tbPMCheckSheet" Visible="false">
            <HeaderTemplate>PM CHECKSHEET</HeaderTemplate>
            <ContentTemplate>


                <asp:GridView ID="GridView7" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid" PageSize="20">
                    <Columns>

                        <asp:BoundField DataField="ID" HeaderText="ID" Visible="False">
                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                        </asp:BoundField>

                        <asp:BoundField DataField="Path" HeaderText="Path" Visible="False">
                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                        </asp:BoundField>

                        <asp:BoundField DataField="Filename" HeaderText="File">
                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                            <ItemStyle CssClass="req-color-blue ems-align-center ems-nowrap" />
                        </asp:BoundField>
                        <asp:TemplateField
                            ShowHeader="False">
                            <ItemTemplate>
                                <asp:Button ID="btnAddToCard" runat="server" Text="View" CausesValidation="false"
                                    CommandName="ViewSheet" CommandArgument='<%# Eval("Path") + "|" + Eval("Filename") %>' />
                            </ItemTemplate>
                            <HeaderStyle CssClass="req-h-40px"></HeaderStyle>
                            <ItemStyle CssClass="ems-align-center ems-align-middle req-w-50px"></ItemStyle>
                        </asp:TemplateField>


                    </Columns>
                    <EditRowStyle CssClass="ems-align-center ems-align-middle" />
                    <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
                    <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
                    <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />

                </asp:GridView>

            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel3" ID="tpTreatmentCountermeasure" Visible="False">
            <HeaderTemplate>WORK DETAILS</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlTreatmentCMeasure" runat="server">
                    <table class="css-table">
                        <tr>
                            <td colspan="6" class="css-header">OTHER WORKS IN DETAILED</td>
                        </tr>
                        <tr>
                            <td class="req-w-7-pct"></td>

                            <td class="req-w-10-pct ems-align-center"><span>SET-UP QTY<br />
                                <asp:TextBox ID="txtSetupQTY" runat="server" CssClass="css-input50 ems-text-black req-w-60px"></asp:TextBox>
                            </span></td>
                            <td class="req-w-10-pct ems-align-center"><span>WIP QTY<br />
                                <asp:TextBox ID="txtWIPQTY" runat="server" CssClass="css-input50 ems-text-black req-w-60px"></asp:TextBox></span></td>
                            <td class="req-w-13-pct ems-align-center"><span>BOX/BOARD QTY<br />
                                <asp:TextBox ID="txtBOXBOARDQTY" runat="server" CssClass="css-input50 ems-text-black req-w-60px"></asp:TextBox></span></td>
                            <td class="req-w-6-pct">&nbsp;</td>
                            <td class="req-w-10-pct">ACCOUNT NO&nbsp;</td>
                            <td class="req-w-16-pct">DATE/TIME STARTED</td>
                            <td class="req-w-16-pct">DATE/TIME ENDED</td>
                            <caption>
                                &nbsp;</caption>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 1: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender8" runat="server" TargetControlID="tbxTreatment1" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="filter_tbxTreatment1" />
                                <asp:TextBox ID="tbxWD1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('1');"></asp:TextBox>
                                <asp:RequiredFieldValidator ID="RequiredFieldValidator10" runat="server" ControlToValidate="tbxWD1" ErrorMessage="[[WORK DETAILS]] - No Work Details" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc1" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate1" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDDate1" runat="server" ControlToValidate="tbx1DateStart" ErrorMessage="[Work Details] - Date Started 1 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime1" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDTime1" runat="server" ControlToValidate="tbx1TimeStart" ErrorMessage="[Work Details] - Time Started 1 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate1End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDDateEnd1" runat="server" ControlToValidate="tbx1DateEnd" ErrorMessage="[Work Details] - Date Ended 1 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime1End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDTimeEnd1" runat="server" ControlToValidate="tbx1TimeEnd" ErrorMessage="[Work Details] - Time Ended 1 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 2: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender9" runat="server" TargetControlID="tbxTreatment2" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="filter_tbxTreatment2" />
                                <asp:TextBox ID="tbxWD2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('2');"></asp:TextBox>
                            </td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc2" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate2" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator14" runat="server" ControlToValidate="tbx2DateStart" ErrorMessage="[Work Details] - Date Started 2 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime2" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator24" runat="server" ControlToValidate="tbx2TimeStart" ErrorMessage="[Work Details] - Time Started 2 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate2End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" ControlToValidate="tbx2DateEnd" ErrorMessage="[Work Details] - Date Ended 2 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime2End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator23" runat="server" ControlToValidate="tbx2TimeEnd" ErrorMessage="[Work Details] - Time Ended 2 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 3: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender10" runat="server" TargetControlID="tbxTreatment3" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="filter_tbxTreatment3" />
                                <asp:TextBox ID="tbxWD3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('3');"></asp:TextBox>
                            </td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc3" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate3" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator25" runat="server" ControlToValidate="tbx3DateStart" ErrorMessage="[Work Details] - Date Started 3 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime3" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator26" runat="server" ControlToValidate="tbx3TimeStart" ErrorMessage="[Work Details] - Time Started 3 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate3End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator16" runat="server" ControlToValidate="tbx3DateEnd" ErrorMessage="[Work Details] - Date Ended 3 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime3End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator17" runat="server" ControlToValidate="tbx3TimeEnd" ErrorMessage="[Work Details] - Time Ended 3 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 4: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender11" runat="server" TargetControlID="tbxTreatment4" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe4" />
                                <asp:TextBox ID="tbxWD4" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('4');"></asp:TextBox></td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc4" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate4" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator18" runat="server" ControlToValidate="tbx4DateStart" ErrorMessage="[Work Details] - Date Started 4 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime4" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator29" runat="server" ControlToValidate="tbx4TimeStart" ErrorMessage="[Work Details] - Time Started 4 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate4End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator19" runat="server" ControlToValidate="tbx4DateEnd" ErrorMessage="[Work Details] - Date Ended 4 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime4End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator30" runat="server" ControlToValidate="tbx4TimeEnd" ErrorMessage="[Work Details] - Time Ended 4 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 5: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender12" runat="server" TargetControlID="tbxTreatment5" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe5" />
                                <asp:TextBox ID="tbxWD5" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('5');"></asp:TextBox></td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc5" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate5" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator31" runat="server" ControlToValidate="tbx5DateStart" ErrorMessage="[Work Details] - Date Ended 5 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime5" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator32" runat="server" ControlToValidate="tbx5TimeStart" ErrorMessage="[Work Details] - Time Ended 5 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate5End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator33" runat="server" ControlToValidate="tbx5DateEnd" ErrorMessage="[Work Details] - Date Ended 5 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime5End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator34" runat="server" ControlToValidate="tbx5TimeEnd" ErrorMessage="[Work Details] - Time Ended 5 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 6: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender13" runat="server" TargetControlID="tbxTreatment6" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe6" />
                                <asp:TextBox ID="tbxWD6" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('6');"></asp:TextBox></td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc6" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate6" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator20" runat="server" ControlToValidate="tbx6DateStart" ErrorMessage="[Work Details] - Date Ended 6 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime6" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator35" runat="server" ControlToValidate="tbx6TimeStart" ErrorMessage="[Work Details] - Time Ended 6 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate6End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator36" runat="server" ControlToValidate="tbx6DateEnd" ErrorMessage="[Work Details] - Date Ended 6 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime6End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator37" runat="server" ControlToValidate="tbx6TimeEnd" ErrorMessage="[Work Details] - Time Ended 6 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                        <tr>
                            <td class="auto-style2 req-valign-top">Item 7: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender14" runat="server" TargetControlID="tbxTreatment7" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe7" />
                                <asp:TextBox ID="tbxWD7" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('7');"></asp:TextBox></td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc7" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate7" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator21" runat="server" ControlToValidate="tbx7DateStart" ErrorMessage="[Work Details] - Date Ended 7 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime7" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator38" runat="server" ControlToValidate="tbx7TimeStart" ErrorMessage="[Work Details] - Time Ended 7 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate7End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator39" runat="server" ControlToValidate="tbx7DateEnd" ErrorMessage="[Work Details] - Date Ended 7 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime7End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator40" runat="server" ControlToValidate="tbx7TimeEnd" ErrorMessage="[Work Details] - Time Ended 7 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 8: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender15" runat="server" TargetControlID="tbxTreatment8" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe8" />
                                <asp:TextBox ID="tbxWD8" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('8');"></asp:TextBox></td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc8" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate8" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator22" runat="server" ControlToValidate="tbx8DateStart" ErrorMessage="[Work Details] - Date Ended 8 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime8" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator41" runat="server" ControlToValidate="tbx8TimeStart" ErrorMessage="[Work Details] - Time Ended 8 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate8End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator42" runat="server" ControlToValidate="tbx8DateEnd" ErrorMessage="[Work Details] - Date Ended 8 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime8End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator43" runat="server" ControlToValidate="tbx8TimeEnd" ErrorMessage="[Work Details] - Time Ended 8 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 9: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender16" runat="server" TargetControlID="tbxTreatment9" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe9" />
                                <asp:TextBox ID="tbxWD9" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('9');"></asp:TextBox></td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc9" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate9" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator44" runat="server" ControlToValidate="tbx9DateStart" ErrorMessage="[Work Details] - Date Ended 9 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime9" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator45" runat="server" ControlToValidate="tbx9TimeStart" ErrorMessage="[Work Details] - Time Ended 9 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate9End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator46" runat="server" ControlToValidate="tbx9DateEnd" ErrorMessage="[Work Details] - Date Ended 9 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime9End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator47" runat="server" ControlToValidate="tbx9TimeEnd" ErrorMessage="[Work Details] - Time Ended 9 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                        <tr>
                            <td class="req-valign-top">Item 10: </td>
                            <td colspan="4" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender17" runat="server" TargetControlID="tbxTreatment10" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe10" />
                                <asp:TextBox ID="tbxWD10" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('10');"></asp:TextBox></td>
                            <td class="auto-style28 req-valign-top">
                                <asp:TextBox ID="tbxWAcc10" runat="server" CssClass="css-input90 req-bg-hex-f9f9f9" onkeydown="return false;" ValidationGroup="vgFormMain"></asp:TextBox>
                            </td>
                            <td class="req-valign-top">
                                <asp:TextBox ID="tbxWDate10" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator48" runat="server" ControlToValidate="tbx10DateStart" ErrorMessage="[Work Details] - Date Ended 10 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime10" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator49" runat="server" ControlToValidate="tbx10TimeStart" ErrorMessage="[Work Details] - Time Ended 10 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                            <td class="auto-style27 req-valign-top">
                                <asp:TextBox ID="tbxDate10End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator50" runat="server" ControlToValidate="tbx10DateEnd" ErrorMessage="[Work Details] - Date Ended 10 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                <br />
                                <asp:TextBox ID="tbxTime10End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator51" runat="server" ControlToValidate="tbx10TimeEnd" ErrorMessage="[Work Details] - Time Ended 10 is Empty Field" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                            </td>
                        </tr>
                    </table>
                    <table class="css-table">

                        <tr>
                            <td class="req-valign-top">&nbsp;</td>
                            <td colspan="6" class="req-valign-top req-pad-1px">
                                <ajaxToolkit:FilteredTextBoxExtender ID="ftbe10" runat="server" TargetControlID="tbxTreatment10" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="filter_legacyTreatment10" />
                                <asp:TextBox ID="tbxTreatment10" runat="server" Columns="40" Rows="3" onchange="ActionTaken('10');" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment9" runat="server" Columns="40" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment8" runat="server" Columns="40" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment7" runat="server" Columns="40" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment6" runat="server" Columns="40" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment5" runat="server" Columns="40" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment4" runat="server" Columns="40" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment3" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment2" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbxTreatment1" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" CssClass="req-w-10px"></asp:TextBox>

                                <asp:TextBox ID="tbx1DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx2DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx3DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx4DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx5DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx6DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx7DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx8DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx9DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx10DateStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>

                                <asp:TextBox ID="tbx1TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx2TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx3TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx4TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx5TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx6TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx7TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx8TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx9TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx10TimeStart" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>

                                <asp:TextBox ID="tbx1DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx2DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx3DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx4DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx5DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx6DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx7DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx8DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx9DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx10DateEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>

                                <asp:TextBox ID="tbx1TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx2TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx3TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx4TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx5TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx6TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx7TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx8TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx9TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                                <asp:TextBox ID="tbx10TimeEnd" runat="server" CssClass="css-nocolor req-w-10px"></asp:TextBox>
                            </td>

                        </tr>
                    </table>
                    <table class="css-table">
                        <tr>
                            <td class="auto-style31 ems-size-relative-sm">Did you power OFF the tester before changing or Re-Inserting the Tester Board/Test Board? (Mittomonai claim)

                                    <asp:RequiredFieldValidator ID="rfvSituation1" runat="server" ControlToValidate="ddlMittomonaiClaim" ErrorMessage="[WORK DETAILS] - No Mittomonai Claim" SetFocusOnError="True" ValidationGroup="vgFormMain" InitialValue="0" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                            </td>
                            <td>

                                <asp:DropDownList ID="ddlMittomonaiClaim" runat="server" CssClass="css-combobox40">
                                    <asp:ListItem Selected="True" Value="0">Select</asp:ListItem>
                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                    <asp:ListItem Value="No">No</asp:ListItem>
                                    <asp:ListItem Value="Not Applicable">Not Applicable</asp:ListItem>
                                </asp:DropDownList>

                            </td>
                        </tr>
                        <tr>
                            <td class="auto-style22 req-w-50-pct">* Do not change m/c situation if burned chip and teleco abnormality happened.<br />
                                * Request QC analysis if any possibility of burned chip mode,except in the case of LIMIT online.</td>
                            <td>&nbsp;</td>
                        </tr>
                    </table>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel ID="tpAnalysis" runat="server" HeaderText="TabPanel1" Visible="False">
            <HeaderTemplate>ACTION TAKEN</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlAnalysis" runat="server">
                    <div>
                        <table class="ems-width-100-pct">
                            <tr>
                                <td class="css-header">CAUSE AND VALIDATION</td>
                            </tr>
                            <tr>
                                <td class="ems-width-100-pct">
                                    <table class="ems-width-100-pct">
                                        <tr>
                                            <td class="css-td20percent">WHY 1:
                                                <asp:RequiredFieldValidator ID="rfvWhy1" runat="server" ControlToValidate="tbxWhy1" ErrorMessage="[DOP] - Why 1 Field is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:TextBox ID="tbxWhy1" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain" MaxLength="255"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td class="css-td20percent">WHY 2:
                                                <asp:RequiredFieldValidator ID="rfvWhy2" runat="server" ControlToValidate="tbxWhy2" ErrorMessage="[DOP] - Why 2 Field is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:TextBox ID="tbxWhy2" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain" MaxLength="255"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td class="css-td20percent">WHY 3:&nbsp;<asp:RequiredFieldValidator ID="rfvWhy3" runat="server" ControlToValidate="tbxWhy3" ErrorMessage="[DOP] - Why 3 Field is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:TextBox ID="tbxWhy3" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain" MaxLength="255"></asp:TextBox>
                                                <asp:DropDownList ID="ddlWhy4" runat="server" AutoPostBack="True" OnSelectedIndexChanged="ddlWhy4_SelectedIndexChanged" Visible="False">
                                                </asp:DropDownList>
                                                <asp:TextBox ID="txt4M_PM" runat="server" CssClass="css-input10" MaxLength="255" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                            </td>
                                        </tr>
                                         <tr>
                                            <td class="css-td20percent">WHY 4:
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator635" runat="server" ControlToValidate="tbxWhy5" ErrorMessage="[DOP] - Why 4 Field is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:TextBox ID="tbxWhy5" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain" MaxLength="255"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td class="css-td20percent">4M:&nbsp;</td>
                                            <td>
                                                <asp:DropDownList ID="ddl4m" runat="server" AppendDataBoundItems="True" AutoPostBack="True">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="1">MAN</asp:ListItem>
                                                    <asp:ListItem Value="2">MACHINE</asp:ListItem>
                                                    <asp:ListItem Value="3">MATERIAL</asp:ListItem>
                                                    <asp:ListItem Value="4">METHOD</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td></td>
                            </tr>
                            <tr>
                                <td class="css-header">BM CAUSE ANALYSIS

                                </td>
                            </tr>
                            <tr>
                                <td colspan="2">
                                    <table class="css-tablewBorder req-w-85-pct" border="1">
                                        <tr>
                                            <td class="auto-style29 req-text-left">ITEMS</td>
                                            <td class="auto-style30 ems-align-center">CAUSE</td>
                                            <td class="auto-style30 ems-align-center">PREVENTION</td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style19"></td>
                                            <td class="auto-style19 ems-align-center">
                                                <asp:DropDownList ID="ddCauseOptions" runat="server" AppendDataBoundItems="True" AutoPostBack="True" CssClass="req-w-280px">
                                                </asp:DropDownList>
                                                <% If lblBMStatusID.Text = "3" Then %>
                                                <asp:RequiredFieldValidator ID="rfvWhy4" runat="server" ControlToValidate="tbx4MCause1" ErrorMessage="[DOP] - Cause is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>

                                                <% end if %>
                                            </td>


                                            <td class="auto-style19 ems-align-center">
                                                <asp:DropDownList ID="ddPrevOptions" runat="server" AppendDataBoundItems="True" AutoPostBack="True" CssClass="req-w-280px">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="PERIODIC INSPECTION">PERIODIC INSPECTION</asp:ListItem>
                                                    <asp:ListItem Value="OFFLINE BOX REPAIR">OFFLINE BOX REPAIR</asp:ListItem>
                                                    <asp:ListItem Value="RECURRING BM COUNTERMEASSURE">RECURRING BM COUNTERMEASSURE</asp:ListItem>
                                                    <asp:ListItem Value="EDUCATION">EDUCATION</asp:ListItem>
                                                    <asp:ListItem Value="OTHERS"></asp:ListItem>
                                                </asp:DropDownList>
                                                <% If lblBMStatusID.Text = "3" Then %>
                                                <asp:RequiredFieldValidator ID="rfvWhy5" runat="server" ControlToValidate="tbx4MPrev1" ErrorMessage="[DOP] - Prevention is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <% end if %>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="req-text-left"></td>
                                            <td class="ems-align-center">
                                                <asp:TextBox ID="tbx4MCause1" runat="server" CssClass="css-input100" Enabled="False"></asp:TextBox></td>
                                            <td class="ems-align-center">
                                                <asp:TextBox ID="tbx4MPrev1" runat="server" CssClass="css-input100" Enabled="False"></asp:TextBox></td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                        </table>
                        <br />
                        <table class="css-table">
                            <tr>
                                <td class="css-header">UNKNOWN OR NO NEED PREVENTION</td>
                            </tr>
                            <tr>
                                <td>
                                    <asp:TextBox ID="tbxPMUnknown" runat="server" CssClass="css-input100" ValidationGroup="vgFormMain" Columns="40" Rows="5" TextMode="MultiLine" onchange="TreatmentVal('1');"></asp:TextBox>
                                </td>
                            </tr>
                            <tr>
                                <td></td>
                            </tr>
                            <tr>
                                <td class="css-header">ACTION TAKEN<asp:RequiredFieldValidator ID="RequiredFieldValidator279" runat="server" ControlToValidate="tbxQAction" ErrorMessage="[Analysis] - No Action Taken" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <asp:TextBox ID="tbxQAction" runat="server" CssClass="css-input100" Rows="4" TextMode="MultiLine"></asp:TextBox>
                                </td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel3" ID="tpReplacedParts" Visible="False">
            <HeaderTemplate>REPLACED PARTS</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlReplacedParts" runat="server">
                    <div>
                        <table class="ems-width-100-pct">
                            <tr>
                                <td class="css-header">CHANGED PARTS </td>
                            </tr>
                            <tr>
                                <td class="ems-width-100-pct">
                                    <table class="css-table">
                                        <tr>
                                            <td class="req-w-25-pct">ITEM NAME</td>
                                            <td class="req-w-40-pct">TYPE</td>
                                            <td class="req-w-15-pct">QTY</td>
                                            <td class="req-w-5-pct">&nbsp;</td>
                                            <td class="req-w-5-pct">&nbsp;</td>
                                            <td class="req-w-5-pct">&nbsp;</td>
                                            <td class="req-w-5-pct">&nbsp;</td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsName1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator8" runat="server" ControlToValidate="tbxChangePartsName1" ErrorMessage="[Replaced Parts] - Required Change Parts Name # 1" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsType1" runat="server" CssClass="css-input95" ValidationGroup="vgFormMain"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator9" runat="server" ControlToValidate="tbxChangePartsType1" ErrorMessage="[Replaced Parts] - Required Change Parts Type # 1" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender1" runat="server" TargetControlID="tbxChangePartsQty1" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender1" />
                                                <asp:TextBox ID="tbxChangePartsQty1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator11" runat="server" ControlToValidate="tbxChangePartsQty1" ErrorMessage="[Replaced Parts] - Required Change Parts Qty # 1" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td>&nbsp;</td>

                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsName2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsType2" runat="server" CssClass="css-input95" ValidationGroup="vgFormMain" MaxLength="500"></asp:TextBox></td>
                                            <td>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender2" runat="server" TargetControlID="tbxChangePartsQty2" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender2" />
                                                <asp:TextBox ID="tbxChangePartsQty2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                            <td>&nbsp;</td>

                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsName3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsType3" runat="server" CssClass="css-input95" ValidationGroup="vgFormMain" MaxLength="500"></asp:TextBox></td>
                                            <td>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender3" runat="server" TargetControlID="tbxChangePartsQty3" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender3" />
                                                <asp:TextBox ID="tbxChangePartsQty3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                            <td>&nbsp;</td>

                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsName4" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsType4" runat="server" CssClass="css-input95" MaxLength="500"></asp:TextBox></td>
                                            <td>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender4" runat="server" TargetControlID="tbxChangePartsQty4" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender4" />
                                                <asp:TextBox ID="tbxChangePartsQty4" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                            <td>&nbsp;</td>

                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsName5" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                            <td>
                                                <asp:TextBox ID="tbxChangePartsType5" runat="server" CssClass="css-input95" MaxLength="500"></asp:TextBox></td>
                                            <td>
                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender5" runat="server" TargetControlID="tbxChangePartsQty5" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender5" />
                                                <asp:TextBox ID="tbxChangePartsQty5" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                            <td>&nbsp;</td>

                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                            <td>&nbsp;</td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                        </table>
                        <table>
                            <tr class="req-w-50-pct">
                                <td>

                                    <asp:RadioButtonList ID="rblChangePartsNewReworked1" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>

                                    <asp:RadioButtonList ID="rblChangePartsNewReworked2" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsNewReworked3" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsNewReworked4" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsNewReworked5" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>

                                </td>
                                <td>

                                    <asp:TextBox ID="tbxChangePartsMonths1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <asp:TextBox ID="tbxChangePartsMonths2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <asp:TextBox ID="tbxChangePartsMonths3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <asp:TextBox ID="tbxChangePartsMonths4" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <asp:TextBox ID="tbxChangePartsMonths5" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>

                                </td>
                            </tr>
                            <tr>
                                <td>

                                    <asp:TextBox ID="tbxChangePartsDate2" runat="server" AutoPostBack="True" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" BehaviorID="_content_CalendarExtender1" TargetControlID="tbxChangePartsDate2" />
                                    <asp:TextBox ID="tbxChangePartsDate1" runat="server" AutoPostBack="True" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" BehaviorID="_content_CalendarExtender2" TargetControlID="tbxChangePartsDate1" />
                                    <asp:TextBox ID="tbxChangePartsDate3" runat="server" AutoPostBack="True" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <ajaxToolkit:CalendarExtender ID="CalendarExtender3" runat="server" BehaviorID="_content_CalendarExtender3" TargetControlID="tbxChangePartsDate3" />
                                    <asp:TextBox ID="tbxChangePartsDate4" runat="server" AutoPostBack="True" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <ajaxToolkit:CalendarExtender ID="CalendarExtender4" runat="server" BehaviorID="_content_CalendarExtender4" TargetControlID="tbxChangePartsDate4" />
                                    <asp:TextBox ID="tbxChangePartsDate5" runat="server" AutoPostBack="True" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                    <ajaxToolkit:CalendarExtender ID="CalendarExtender5" runat="server" BehaviorID="_content_CalendarExtender5" TargetControlID="tbxChangePartsDate5" />

                                </td>
                                <td>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked1" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked2" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked3" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked4" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked5" runat="server" RepeatDirection="Horizontal" Visible="False" CssClass="ems-width-100-pct">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>

                                </td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpQualityConfirmation" Visible="False">
            <HeaderTemplate>QUALITY</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlQualityConfirmation" runat="server">
                    <div>
                        <table class="tbfont ems-width-100-pct">
                            <tr>
                                <td class="css-header">QUALITY CHECK</td>
                            </tr>
                            <tr>
                                <td>
                                    <table class="css-table-01">
                                        <tr>
                                            <td class="auto-style23"><strong>CHECK ITEMS</strong> (Confirmation After BM)<br /><small>Upload the corresponding pictures in Evidence Making using the QUALITY CHECK category. Use both BEFORE and AFTER for BOX, TESTER and EDS Overdrive. N/A requires the applicable selection or reason.</small></td>
                                            <td class="auto-style24"><strong>PRODUCTION </strong></td>
                                            <td class="auto-style24"><strong>TE Confirmation<asp:RequiredFieldValidator ID="RequiredFieldValidator281" runat="server" ControlToValidate="txtJudge" ErrorMessage="[Quality] - Incomplete Judgement" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </strong></td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style19">Is this occurred only in a certain channel in low yld investigation (MULTI-CHANNEL ONLY)?
                                                 <asp:TextBox ID="txtProd" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                                <asp:TextBox ID="txtJudge" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                            <td class="auto-style10">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator253" runat="server" ControlToValidate="tbxQProd1" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <asp:DropDownList ID="tbxQProd1" runat="server" Visible="False" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10">
                                                <asp:DropDownList ID="ddlQJudgement1" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality();">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td><%If (Me.txtReqProc.Text = "EDS") Then %>Confirm device name E-lotslip vs. Machine Montouch Wafer Display and with evidence?<%Else%>Confirm device name, lot slip vs. OIS is tally and with evidence?<%End If%>
                                                 <%-- Historical values remain server-side for existing save and report contracts. --%>
                                                 <asp:TextBox ID="tbxLotSlipvsOIS" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator254" runat="server" ControlToValidate="tbxQProd2" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <asp:DropDownList ID="tbxQProd2" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('2');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="text-center">
                                                <asp:DropDownList ID="ddlQJudgement2" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style19"><%If (Me.txtReqProc.Text = "EDS") Then %>Confirm program name E-lotslip vs. Tester Program Loaded, flow (A?) and with evidence?<%Else%>Confirm program name loaded, test Flow (A?) vs. OIS and with evidence?<%End If%>
                                                <asp:TextBox ID="tbxLoadOIS" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="tbxLoadTestFlow" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="auto-style10">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator255" runat="server" ControlToValidate="tbxQProd3" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxQProd3" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('3');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10">
                                                <asp:DropDownList ID="ddlQJudgement3" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style19">
                                                <asp:Label ID="lblFTADisk" runat="server">Confirm A-Disk Used (ICT1800)? / System Version Check and with evidence?</asp:Label>&nbsp;
                                                <asp:TextBox ID="tbxFTADisk" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="auto-style10">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator256" runat="server" ControlToValidate="tbxQProd4" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxQProd4" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('4');" ValidationGroup="vgFormMain" Visible="False">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10">
                                                <asp:DropDownList ID="ddlQJudgement4" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style19">Conduct Tester CPU Change, Repair or virus scanning?</td>
                                            <td class="auto-style19"></td>
                                            <td class="auto-style10">
                                                <asp:DropDownList ID="ddlCPUtest" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" AutoPostBack="True" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="3" class="auto-style19">If yes, With picture evidence.
                                                    <asp:TextBox ID="tbxTestSN" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="20" ValidationGroup="vgFormMain"></asp:TextBox>

                                                <asp:Label ID="Label5" runat="server" Text="Take picture evidence: (ICT8000, ICT2000/2000HV/2011" CssClass="ems-text-danger"></asp:Label>
                                                <br />
                                                &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp<asp:Label ID="Label55" runat="server" Text="1.Tester Serial   2.IP Address   3.Tester QR   4.Envi setting" CssClass="ems-text-danger"></asp:Label>
                                                <br />
                                            </td>
                                        </tr>
                                        <tr id="Quality1EDSCSP" runat="server">
                                            <td runat="server" class="auto-style19">Need to conduct repeat accuracy check in burned chip mode n=10pcsx10times
                                            </td>

                                            <td class="auto-style10" runat="server">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %>

                                                <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator257" runat="server" ControlToValidate="tbxQProd5" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <%End If %>
                                                <asp:DropDownList ID="tbxQProd5" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('5');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10" runat="server">
                                                <asp:DropDownList ID="ddlQJudgement5" AutoPostBack="True" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr id="Quality2EDSCSP" runat="server">
                                            <td runat="server">Lot Monitoring (Bunrui/ mix check) 10 pcs. min (OPERATIONAL REQUEST ONLY)&nbsp;
                                                 <%If ddlMCStatus.SelectedValue = "Operational" Then %>
                                                <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator282" runat="server" ControlToValidate="ddlQJudgement14" ErrorMessage="[Quality] - Lot Monitoring is Required" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <% End If %>
                                                <% End If %>
                                                 &nbsp;
                                            </td>
                                            <td class="text-center" runat="server">

                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %>
                                                <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator258" runat="server" ControlToValidate="tbxQProd6" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>
                                                <% End If %>

                                                <asp:DropDownList ID="tbxQProd6" runat="server" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="text-center" runat="server">
                                                <asp:DropDownList ID="ddlQJudgement14" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="req-border-bottom-0-none-white req-border-bottom-width-thin req-border-bottom-style-solid">Confirm connected Option/External Equipment Address, setting value and with evidence?
                                                <asp:TextBox ID="tbxExternalAccessories" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:TextBox ID="tbxExternalAccessories_B" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="tbxExternalAccessories0" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:TextBox ID="tbxExternalAccessories_B0" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="tbxExternalAccessories1" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:TextBox ID="tbxExternalAccessories_B1" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="tbxExternalAccessories2" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:TextBox ID="tbxExternalAccessories_B2" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="tbxExternalAccessories3" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:TextBox ID="tbxExternalAccessories_B3" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>

                                            <td class="text-center req-valign-top">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator259" runat="server" ControlToValidate="tbxQProd7" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxQProd7" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('7');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="text-center req-valign-top">
                                                <asp:DropDownList ID="ddlQJudgement6" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                              <tr >
                                            <td runat="server" class="auto-style19">Is the Data of Memory Device was being check (Pass & Retention check) with Picture evidence?
                                            </td>

                                            <td class="auto-style10" runat="server">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %>

                                                    <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator59" runat="server" ControlToValidate="ddlQc1" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                    <%End If %>
                                                <%End If %>
                                                <asp:DropDownList ID="ddlQc1" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('5');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10" runat="server">
                                                <asp:DropDownList ID="ddlQc2" AutoPostBack="True" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <table class="ems-width-100-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">

                                                    <tr>
                                                        <td rowspan="3" class="auto-style41 ems-border-style-solid req-border-color-inherit ems-border-width-1 req-items-center ems-align-center">
                                                            <asp:Image ID="Image3" runat="server" ImageUrl="~/Assets/Images/stamp.png" CssClass="req-h-84px req-w-103px" />
                                                        </td>
                                                        <td class="req-w-20-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">Request To:
                                                    <%If (userData_Position.Text = "TE" And lblBMStatusID.Text = "3") And (lblPriority.Text = "QUALITY BM") Then  %>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator466" runat="server" ControlToValidate="tbxRequestTo" ErrorMessage="[Quality] -Request To" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                            <% End if %>
                                                        </td>
                                                        <td colspan="2" class="ems-width-60-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">

                                                            <asp:TextBox ID="tbxRequestTo" runat="server" CssClass="css-input20 ems-width-100-pct" ValidationGroup="vgFormMain"></asp:TextBox>

                                                        </td>
                                                    </tr>


                                                    <tr>


                                                        <td class="req-w-20-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">GL Confirmation :
                                                   <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") And (lblPriority.Text = "QUALITY BM") Then  %>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator467" runat="server" ControlToValidate="tbxGLConf" ErrorMessage="[Quality] - GL Confirmation" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                            <% End if %>
                                                        </td>
                                                        <td colspan="2" class="ems-width-60-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">

                                                            <asp:TextBox ID="tbxGLConf" runat="server" CssClass="css-input20 ems-width-100-pct" ValidationGroup="vgFormMain"></asp:TextBox>

                                                        </td>
                                                    </tr>
                                                    <tr>


                                                        <td class="req-w-20-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">Remarks :
                                                 <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") And (lblPriority.Text = "QUALITY BM") Then  %>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator468" runat="server" ControlToValidate="tbxRemarksGL" ErrorMessage="[Quality] - Remarks" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                            <% End if %>
                                                        </td>
                                                        <td colspan="2" class="ems-width-60-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">

                                                            <asp:TextBox ID="tbxRemarksGL" runat="server" CssClass="css-input20 ems-width-100-pct" ValidationGroup="vgFormMain"></asp:TextBox>

                                                        </td>
                                                    </tr>
                                                    <tr>
                                                        <td colspan="2" class="ems-border-style-solid req-border-color-inherit ems-border-width-1 req-w-40-pct">Changing Point(When) ?
                                                  <%If (userData_Position.Text = "TE" And lblBMStatusID.Text = "3") And (lblPriority.Text = "QUALITY BM") Then  %>
                                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator469" runat="server" ControlToValidate="tbxChangePoint" ErrorMessage="[Quality] - Changing Point" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                            <% End if %>
                                                        </td>

                                                        <td colspan="2" class="ems-width-60-pct ems-border-style-solid req-border-color-inherit ems-border-width-1">

                                                            <asp:TextBox ID="tbxChangePoint" runat="server" CssClass="css-input20 ems-width-100-pct" ValidationGroup="vgFormMain"></asp:TextBox>

                                                        </td>

                                                    </tr>

                                                </table>

                                            </td>
                                        </tr>
                                        <tr id="OverdriveCheck" runat="server">
                                            <td runat="server" class="auto-style12">Confirm Overdrive Check, With picture evidence (Before and After).
                                                 <asp:TextBox ID="txtOverDriveBefore" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:TextBox ID="txtOverDriveAFter" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="auto-style26" runat="server">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator260" runat="server" ControlToValidate="tbxEDSCS1Pprod" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxEDSCS1Pprod" runat="server" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style26" runat="server">
                                                <asp:DropDownList ID="tbxEDSCSP1quality" runat="server" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style19">Confirm Last test no.check and with evidence?
                                                 <asp:TextBox ID="tbxLastTestNoCheck" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>

                                            <td class="auto-style10">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator261" runat="server" ControlToValidate="tbxQProd8" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>


                                                <asp:DropDownList ID="tbxQProd8" runat="server" Visible="False" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10">
                                                <asp:DropDownList ID="ddlQJudgement7" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style19">Confirm TELEKO check with evidence (m/c print-out or picture)?
                                            </td>

                                            <td class="auto-style10">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator262" runat="server" ControlToValidate="tbxQProd9" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxQProd9" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('9');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10">
                                                <asp:DropDownList ID="ddlQJudgement8" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                    <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>

                                       <%-- <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>--%>
                                          <tr id="OverdriveCheck_Other" runat="server" >
                                            <td class="auto-style12">Overdrive check &nbsp; &nbsp; Before &nbsp;
                                                 <asp:TextBox ID="tbxODBefore" runat="server" CssClass="css-input20" MaxLength="25" ValidationGroup="vgFormMain"></asp:TextBox>
                                                &nbsp; &nbsp; After &nbsp;
                                                 <asp:TextBox ID="tbxODAfter" runat="server" CssClass="css-input20" MaxLength="25" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="auto-style26">&nbsp;
                                            </td>
                                            <td class="auto-style26">
                                                <asp:DropDownList ID="ddOverdrive" runat="server" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                      <%--  <%End If%>--%>
                                        <tr>
                                            <td>Is Tester Boards History Up-dated? (if boards was changed)</td>

                                            <td class="text-center">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator263" runat="server" ControlToValidate="tbxQProd10" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxQProd10" runat="server" Visible="False" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="text-center">
                                                <asp:DropDownList ID="ddlQJudgement9" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>

                                            <td class="auto-style19">Andon to PD GL Conduct affected lots retrieval?</td>
                                            <td class="auto-style10">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator264" runat="server" ControlToValidate="tbxQProd11" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxQProd11" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('11');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style10">
                                                <asp:DropDownList ID="ddlQJudgement10" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr id="Quality3EDSCSP" runat="server">
                                            <td runat="server">5s Check (Tester drawer, cover and screw are all complete and properly returned?)</td>
                                            <td class="text-center" runat="server">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %>
                                                <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator265" runat="server" ControlToValidate="tbxQProd12" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <%End If %>
                                                <%End If %>

                                                <asp:DropDownList ID="tbxQProd12" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('12');" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="text-center" runat="server">
                                                <asp:DropDownList ID="ddlQJudgement11" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style36">Tester Network Connection? (is it properly connect?)<asp:TextBox ID="txtQ11" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                            <td class="auto-style37">
                                                <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator266" runat="server" ControlToValidate="tbxQProd13" ErrorMessage="[Quality] - No Production" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><%End If %>

                                                <asp:DropDownList ID="tbxQProd13" runat="server" Visible="False" CssClass="css-combobox100">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="auto-style37">
                                                <asp:DropDownList ID="ddlQJudgement12" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="3" class="auto-style19">
                                                <asp:Label runat="server" ID="lblxDropICCheckAfterWork">Drop IC check after work&nbsp;</asp:Label>
                                                <asp:TextBox ID="tbxDropICCheckAfterWork" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:Label runat="server" ID="lblxDropICCheckBy">&nbsp; pcs. If yes: treated by:</asp:Label>
                                                <asp:TextBox ID="tbxDropICCheckBy" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator244" runat="server" ControlToValidate="tbxDropICCheckAfterWork" ErrorMessage="[Quality] - Drop IC check after work" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <%End If%>
                                                <asp:TextBox ID="tbxQProd14" runat="server" Enabled="False" MaxLength="255" onchange="validateGLQuality('13')" ValidationGroup="vgFormMain" Visible="False" CssClass="req-w-10px"></asp:TextBox>
                                                <asp:DropDownList ID="ddlQJudgement13" runat="server" onchange="validatePMQuality();" ValidationGroup="vgFormMain" Visible="False" CssClass="req-w-30px">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Lot Judgement</td>
                                            <td class="text-center">
                                                <asp:DropDownList ID="ddGLJudgment" runat="server" CssClass="auto-style37" OnSelectedIndexChanged="ddGLJudgment_SelectedIndexChanged" onchange="validateGLQuality('12')" AutoPostBack="True">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Hold">Hold</asp:ListItem>
                                                    <asp:ListItem Value="Pull-out">Pull-out</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="text-center">
                                                <asp:DropDownList ID="ddTEJudgment" runat="server" AutoPostBack="True" CssClass="css-combobox100" OnSelectedIndexChanged="ddTEJudgment_SelectedIndexChanged" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="Hold">Hold</asp:ListItem>
                                                    <asp:ListItem Value="Pull-out">Pull-out</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>&nbsp;</td>
                                            <td class="text-center">
                                                <%If userData_Position.Text = "GL" And lblBMStatusID.Text = "4" %>
                                                <asp:RequiredFieldValidator ID="rfvQualityGLJudgement" runat="server" ControlToValidate="tbxGLJudgment" ErrorMessage="[Quality] - The GL Lot Judgement is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <% End If %>
                                                <asp:TextBox ID="tbxGLJudgment" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="text-center">
                                                <%If userData_Position.Text = "TE" And lblBMStatusID.Text = "3" %>
                                                <asp:RequiredFieldValidator ID="rfvQualityTEJudgement" runat="server" ControlToValidate="tbxTEJudgment" ErrorMessage="[Quality] - The TE Lot Judgement is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <% End If %>
                                                <asp:TextBox ID="tbxTEJudgment" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td class="req-h-10px"></td>
                            </tr>
                            <tr>
                                <td>
                                    <table class="css-table-01 ems-width-100-pct">
                                        <tr>
                                            <td>If BOX was changed? With picture evidence (Before and After Box Change).<asp:Label ID="Label15" runat="server" Visible="False" CssClass="css-nocolor">0</asp:Label>
                                                <asp:TextBox ID="tbxBoxChangedfrom" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="tbxBoxChangedTo" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="txtQ13" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-nocolor req-w-5px"></asp:TextBox>

                                            </td>
                                        </tr>
                                        <tr>
                                            <td>If TESTER was changed? With picture evidence (Before and After Tester Change).<asp:Label ID="Label16" runat="server" Visible="False" CssClass="css-nocolor">0</asp:Label>
                                                <asp:TextBox ID="tbxTesterChangeFrom" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="tbxTesterChangeTo" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <asp:TextBox ID="txtQ14" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td class="req-h-10px"></td>
                            </tr>
                            <tr>
                                <td><strong>QUALITY CHECK ITEMS</strong></td>
                            </tr>
                            <tr>
                                <td>
                                    <table class="css-table-01 ems-width-100-pct">

                                        <tr>
                                            <td class="req-w-65-pct">Is Tester Auto PM check PASS?<asp:RequiredFieldValidator ID="RequiredFieldValidator52" runat="server" InitialValue="0" ControlToValidate="ddlQItemsYN1" ErrorMessage="[Quality] - Tester calibration check PASS" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:DropDownList ID="ddlQItemsYN1" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>

                                            <td class="auto-style19">
                                                <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                 Is Golden Sample check PASS?&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; (n=1 pc)
                                             <%Else%>
                                                 Is Metacera or keep wafer sample check PASS??&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; (n=1 pc)
                                             <%End If%>


                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator248" runat="server" InitialValue="0" ControlToValidate="ddlQItemsYN2" ErrorMessage="[Quality] - Keep Sample Check" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td class="auto-style19">
                                                <asp:DropDownList ID="ddlQItemsYN2" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="auto-style12">Is the object lot and affected lots treated properly?&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator249" runat="server" InitialValue="0" ControlToValidate="ddlQItemsYN3" ErrorMessage="[Quality] - NG Sample Check" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td class="auto-style12">
                                                <asp:DropDownList ID="ddlQItemsYN3" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>

                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Is No IC check FAIL? (1x), with picture evidence.
                                                 <asp:TextBox ID="ddlQItemsNoIC" runat="server" Visible="False" ReadOnly="True" EnableViewState="True" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td>
                                                <asp:DropDownList ID="ddlQItemsYN4" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                </asp:DropDownList>
                                                <asp:TextBox ID="txtQ18" runat="server" CssClass="css-nocolor req-w-5px"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Is Slot Board with PCB Cover (Super Hanyo Box)?<asp:RequiredFieldValidator ID="RequiredFieldValidator251" runat="server" InitialValue="0" ControlToValidate="ddlQItemsYN5" ErrorMessage="[Quality] - No Slot Board with PCB Cover (Super Hanyo Box)" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:DropDownList ID="ddlQItemsYN5" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Pin/Probe mark check request:
                                                 &nbsp;
                                                 Checked by:
                                                 &nbsp;
                                                 <asp:TextBox ID="txtProbeCheckBy" runat="server" CssClass="css-input20" Enabled="False" MaxLength="255" ReadOnly="True"></asp:TextBox>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator28" runat="server" InitialValue="0" ControlToValidate="ddlQItemsYN5" ErrorMessage="[Quality] - No Slot Board with PCB Cover (Super Hanyo Box)" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                            </td>
                                            <td>
                                                <asp:DropDownList ID="ddProbe" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain" AutoPostBack="True">
                                                    <asp:ListItem Value="0" Selected="True">Select</asp:ListItem>
                                                    <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                        </table>

                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel6" ID="tpSummary" Visible="False">
            <HeaderTemplate>SUMMARY</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlSummary" runat="server">
                    <div>
                        <table class="ems-width-100-pct">
                            <tr>
                                <td class="css-header">Summary</td>
                            </tr>
                        </table>
                        <br />
                        <table class="css-table">
                            <tr>
                                <td class="css-td30percent">Current T.E In-Charge of Request:&nbsp;&nbsp;&nbsp; </td>
                                <td class="css-td30percent">
                                    <asp:TextBox ID="tbxCurrentPM" runat="server" onkeydown="return false;" CssClass="css-combobox80"></asp:TextBox></td>
                                <td class="css-td50percent">&nbsp;</td>
                            </tr>
                            <tr>
                                <td class="auto-style19">Classification:<asp:RequiredFieldValidator ID="RequiredFieldValidator58" runat="server" ControlToValidate="ddlPMCategory" ErrorMessage="[Summary] - PM Category Field is Empty" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                </td>
                                <td class="auto-style19">
                                    <asp:DropDownList ID="ddlPMCategory" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain">
                                    </asp:DropDownList></td>
                                <td class="auto-style19"></td>
                            </tr>

                            <tr>
                                <td class="auto-style19">BM Case:</td>
                                <td class="auto-style19">
                                    <asp:TextBox ID="tbxBMCase" runat="server" Enabled="False" Visible="False" CssClass="req-h-22px"></asp:TextBox>
                                    <asp:DropDownList ID="ddBMCase" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList>
                                    <asp:DropDownList ID="ddlBMContentID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Visible="False"></asp:DropDownList>

                                </td>
                                <td class="auto-style19"></td>
                            </tr>
                            <tr>
                                <td>BM Unit:<asp:RequiredFieldValidator ID="RequiredFieldValidator60" runat="server" ControlToValidate="ddlBMUnitID" ErrorMessage="[SUMMARY] - No Selected BM Unit" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                </td>
                                <td>
                                    <asp:DropDownList ID="ddlBMUnitID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" AutoPostBack="True"></asp:DropDownList>
                                    <br />
                                </td>
                                <td></td>
                            </tr>
                            <tr>
                                <td class="auto-style19">BM Point:<asp:RequiredFieldValidator ID="RequiredFieldValidator61" runat="server" ControlToValidate="ddlBMPointID" ErrorMessage="[SUMMARY] - No Selected BM Point" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                </td>
                                <td class="auto-style19">
                                    <asp:DropDownList ID="ddlBMPointID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList>
                                    <br />
                                </td>
                                <td class="auto-style19"></td>
                            </tr>
                            <tr>
                                <td>Work Content:<asp:RequiredFieldValidator ID="RequiredFieldValidator62" runat="server" ControlToValidate="ddlBMWorkContentID" ErrorMessage="[SUMMARY] - No Selected Work Content" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                </td>
                                <td>
                                    <asp:DropDownList ID="ddlBMWorkContentID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                                <td>&nbsp;</td>
                            </tr>
                            <tr>
                                <td class="auto-style6">BM Cause:<!--<asp:RequiredFieldValidator ID = "RequiredFieldValidator63" runat="server" ControlToValidate="ddlBMCauseID" ErrorMessage="[SUMMARY] - No Selected BM Cause" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>-->
                                </td>
                                <td class="auto-style6">
                                    <asp:TextBox runat="server" ID="tbxSummaryBMWhy" CssClass="css-combobox80" Visible="False"></asp:TextBox>
                                    <asp:DropDownList ID="ddlBMCauseID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                                <td class="auto-style6"></td>
                            </tr>
                            <tr>
                                <td>Prevention:<asp:RequiredFieldValidator ID="RequiredFieldValidator64" runat="server" ControlToValidate="ddlPrevMeasureID" ErrorMessage="[SUMMARY] - No Selected Preventive Measure" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                </td>
                                <td>
                                    <asp:DropDownList ID="ddlPrevMeasureID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                                <td>&nbsp;</td>
                            </tr>

                            <tr>
                                <td class="auto-style19"></td>
                                <td class="auto-style19">
                                    <asp:RadioButtonList ID="rdbPMAndon" runat="server" RepeatDirection="Horizontal" Visible="False">
                                        <asp:ListItem Value="With">With</asp:ListItem>
                                        <asp:ListItem Selected="True" Value="Without"> Without</asp:ListItem>
                                    </asp:RadioButtonList>
                                </td>
                                <td class="auto-style19"></td>
                            </tr>
                            <tr>
                                <td class="auto-style19">&nbsp;</td>
                                <td class="auto-style19">
                                    <asp:DropDownList ID="ddlBMINSPN" runat="server" Visible="False">
                                        <asp:ListItem Value="0">Select</asp:ListItem>
                                        <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                        <asp:ListItem Value="No">No</asp:ListItem>
                                    </asp:DropDownList>
                                    <asp:DropDownList ID="ddlPMRemarks" runat="server" ValidationGroup="vgFormMain" Visible="False">
                                        <asp:ListItem Value="0">Select</asp:ListItem>
                                        <asp:ListItem Value="Pass"> Pass</asp:ListItem>
                                        <asp:ListItem Value="Fail"> Fail</asp:ListItem>
                                        <asp:ListItem Value="Fail-&gt;Pass"> Fail -&gt; Pass</asp:ListItem>
                                    </asp:DropDownList>
                                </td>
                            </tr>

                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpEvidenceMakingAfter" Visible="False">
            <HeaderTemplate>(AFTER)EVIDENCE MAKING</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlEvidenceMaking_After" runat="server">
                    <div class="ems-width-100-pct">
                        <table class="css-table">
                            <tr>
                                <td class="css-header">(AFTER) Evidence Making 
                                     <% If lblEvidenc_AfterRef.Text = "1" Then %>
                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator57" runat="server" ControlToValidate="BMEvidence_RCount_After" ErrorMessage="[EM] After Incomplete Evidence Making" SetFocusOnError="True" ValidationGroup="vgFormMain" InitialValue="0" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><% End If %>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table>
                                        <tr>
                                            <td colspan="2">
                                                <asp:Panel ID="frmConfirmation_After" Visible="False" runat="server">
                                                    <asp:Label ID="lblUploadResult_After" runat="server" />
                                                </asp:Panel>
                                                <asp:TextBox ID="BMEvidence_RCount_After" runat="server" CssClass="css-nocolor"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td>Category: </td>
                                            <td>
                                                <asp:DropDownList ID="tbxBMEvidence_Category_After" runat="server" CssClass="css-input90" OnSelectedIndexChanged="tbxBMEvidence_Category_After_SelectedIndexChanged" AutoPostBack="True">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="PHENOMENON">PHENOMENON</asp:ListItem>
                                                    <asp:ListItem Value="MACHINE COUNTER AND VISUAL BIN">MACHINE COUNTER AND VISUAL BIN</asp:ListItem>
                                                    <asp:ListItem Value="PROGRAM LOADED">PROGRAM LOADED</asp:ListItem>
                                                    <asp:ListItem Value="TEST BOARD">TEST BOARD</asp:ListItem>
                                                    <asp:ListItem Value="TEST CABLE">TEST CABLE</asp:ListItem>
                                                    <asp:ListItem Value="TELEKO EVIDENCE">TELEKO EVIDENCE</asp:ListItem>
                                                    <asp:ListItem Value="OTHER EVIDENCE">OTHER EVIDENCE</asp:ListItem>
                                                    <asp:ListItem Value="QUALITY CHECK">QUALITY CHECK</asp:ListItem>
                                                </asp:DropDownList>

                                            </td>
                                        </tr>

                                        <tr id="tr1" runat="server">
                                            <td runat="server">Condition:&nbsp;</td>
                                            <td runat="server">
                                                <asp:DropDownList ID="ddlECondition_After" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>

                                                    <asp:ListItem Value="AFTER">AFTER</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr id="tr2" runat="server">
                                            <td runat="server">CN:&nbsp;</td>
                                            <td runat="server">
                                                <asp:DropDownList ID="ddlCN_after" runat="server" CssClass="css-input90_cn">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="CN1">CN Picture 1</asp:ListItem>
                                                    <asp:ListItem Value="CN2">CN Picture 2</asp:ListItem>
                                                    <asp:ListItem Value="CN3">CN Picture 3</asp:ListItem>
                                                    <asp:ListItem Value="CN4">CN Picture 4</asp:ListItem>
                                                    <asp:ListItem Value="CN5">CN Picture 5</asp:ListItem>
                                                    <asp:ListItem Value="CN6">CN Picture 6</asp:ListItem>
                                                    <asp:ListItem Value="CN7">CN Picture 7</asp:ListItem>
                                                    <asp:ListItem Value="CN8">CN Picture 8</asp:ListItem>
                                                    <asp:ListItem Value="CN9">TESTBOARD CN</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                       <tr>
                                           <td runat="server" class="auto-style19">Quality Defect:&nbsp;</td>
                                            <td runat="server" class="auto-style45">
                                                <asp:DropDownList ID="ddlQualityDefect" runat="server" CssClass="css-input90_cn" Enabled="False">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="TELECO MIXING">TELECO MIXING</asp:ListItem>
                                                    <asp:ListItem Value="UNTESTED PRODUCT">UNTESTED PRODUCT</asp:ListItem>
                                                    <asp:ListItem Value="BURN CHIP(HAKAI)">BURN CHIP(HAKAI)</asp:ListItem>
                                                    <asp:ListItem Value="WRONG USE OF TESTING PROGRAM">WRONG USE OF TESTING PROGRAM</asp:ListItem>                                      
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr id="tr3" runat="server">
                                            <td runat="server">Remarks: </td>
                                            <td runat="server">
                                                <asp:TextBox ID="tbxBMEvidence_Desc_After" runat="server" CssClass="css-input90" />
                                                <br />
                                                <span>Quality Check item (select QUALITY CHECK category):</span>
                                                <asp:TextBox ID="tbxBMEvidence_Title_After" runat="server" CssClass="css-input90" MaxLength="50" list="qcEvidenceItems_After"></asp:TextBox>
                                                <datalist id="qcEvidenceItems_After"><option value="Device name"></option><option value="Program / test flow"></option><option value="A-Disk / system version"></option><option value="CPU / tester serial"></option><option value="External equipment settings"></option><option value="Last test number"></option><option value="No IC check"></option><option value="BOX change"></option><option value="TESTER change"></option><option value="BOX change - N/A"></option><option value="TESTER change - N/A"></option><% If Me.txtReqProc.Text = "EDS" Then %><option value="Overdrive"></option><% End If %></datalist>
                                                <br /><small>Select the matching confirmation item. For unchanged BOX/TESTER, choose its - N/A item, check N/A and enter the reason.</small>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Images: </td>
                                            <td>
                                                <table>
                                                    <tr>
                                                        <td>
                                                            <asp:FileUpload ID="oFile_After" runat="server" /></td>
                                                        <td>
                                                            <asp:CheckBox ID="chbE_NA_After" runat="server" Text="N/A" onchange="changebtnText_After()" /></td>
                                                    </tr>
                                                </table>
                                                <asp:HiddenField runat="server" ID="hfBMEvidence_ImgFile_After" />
                                                <asp:HiddenField runat="server" ID="hfBMEvidence_UploadedBy_After" />
                                                <asp:HiddenField runat="server" ID="hfBMEvidenceID_After" />
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">&nbsp;
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">
                                                <asp:Button runat="server" Text="Upload" ID="btnUpload_After" OnClientClick="return validateEMaking_After();" CssClass="req-h-26px" />
                                                <asp:Button runat="server" Text="Update" ID="btnUpdateEMaking_After" Enabled="False" OnClientClick="return validateEMakingUpdate_After();" />
                                                <asp:Button ID="btnPreview_After" runat="server" Visible="False" Text="Preview" CssClass="req-h-26px" />
                                                <asp:Button ID="btnEMPrintPDF_After" runat="server" Text="Print to PDF" />
                                                <asp:Button ID="btnEMPrintExcell_After" runat="server" OnClick="btnEMPrintExcell_Click" Text="Print to Excel" />
                                            </td>
                                        </tr>
                                    </table>

                                    <br />
                                </td>
                            </tr>

                            <tr>
                                <td>EVIDENCE IMAGE (AFTER)</td>
                            </tr>
                            <tr>
                                <td>
                                    <div class="req-text-left">
                                        <asp:Panel ID="Panel2" runat="server" ScrollBars="Horizontal" CssClass="ems-width-100-pct ems-align-center">
                                            <div class="req-text-left">
                                                <asp:GridView ID="GridView6" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid ems-grid-no-right-margin" DataKeyNames="BMEvidenceID" OnRowDeleting="PendingRecordsGridview6_RowDeleting" OnRowCommand="GridView6_RowCommand" PageSize="30">
                                                    <Columns>
                                                        <asp:TemplateField ShowHeader="False">
                                                            <ItemTemplate>
                                                                <asp:LinkButton ID="LinkButton2" runat="server" CommandName="Select" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>'>EDIT </asp:LinkButton>
                                                                <asp:Label runat="server" Text=" | "></asp:Label>
                                                                <asp:LinkButton ID="LinkButton1" runat="server" CommandName="Delete" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>' OnClientClick="return confirm('Are you sure you want to Delete this entry?');">DELETE </asp:LinkButton>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:BoundField DataField="BMEvidence_Title" HeaderText="ITEM">
                                                            <HeaderStyle CssClass="ems-wrap" />
                                                            <ItemStyle CssClass="ems-wrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMEvidence_Desc" HeaderText="REMARKS">
                                                            <HeaderStyle CssClass="ems-align-center ems-wrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-wrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMEvidence_Category" HeaderText="CATEGORY">
                                                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="Condition" HeaderText="CONDITION" />
                                                        <asp:BoundField DataField="CN" HeaderText="CN" Visible="False" />
                                                        <asp:BoundField DataField="BMEvidence_DateTime" HeaderText="DATE/TIME">
                                                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMEvidence_UploadedBy" HeaderText="UPLOADED BY">
                                                            <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                                            <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                                        </asp:BoundField>

                                                        <asp:TemplateField HeaderText="IMAGE">
                                                            <ItemTemplate>
                                                                <asp:ImageButton ID="Image1" runat="server" CommandName="ZoomImage" CommandArgument='<%# Eval("BMEvidence_ImgFile") %>' ImageUrl='<%# Eval("BMEvidence_ImgFile") %>' CssClass="req-h-64px ems-border-width-1 ems-border-style-solid req-border-color-lightgray req-w-64px" />

                                                            </ItemTemplate>
                                                        </asp:TemplateField>

                                                    </Columns>
                                                    <EditRowStyle CssClass="ems-align-center ems-align-middle" />
                                                    <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
                                                    <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
                                                    <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />
                                                </asp:GridView>
                                            </div>
                                        </asp:Panel>
                                    </div>
                                </td>
                            </tr>

                            <tr>
                                <td></td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpTSC" Visible="False">
            <HeaderTemplate>TSC</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlTSC" runat="server">
                    <div>
                        <table>
                            <tr>
                                <td class="css-header">TROUBLE SHOOTING CHECK SHEET</td>
                            </tr>
                            <tr>
                                <td>&nbsp;
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <div class="req-text-left">
                                        <asp:Panel ID="Panel6" runat="server" ScrollBars="Horizontal" CssClass="ems-width-100-pct ems-align-center">
                                            <div class="req-text-left">
                                                <asp:GridView ID="GridView3" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid ems-grid-no-right-margin" PageSize="100">
                                                    <Columns>
                                                        <asp:BoundField DataField="BMTscName" HeaderText="CHECK SHEET NAME">
                                                            <HeaderStyle CssClass="ems-nowrap" />
                                                            <ItemStyle CssClass="req-text-left ems-wrap req-w-20-pct" />
                                                            
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMTscStandard" HeaderText="STANDARD">
                                                            <HeaderStyle CssClass="ems-nowrap" />
                                                            <ItemStyle CssClass="req-text-left ems-wrap req-w-10-pct" />
                                                            
                                                        </asp:BoundField>
                                                        <asp:BoundField DataField="BMTscAdjustment" HeaderText="ADJUSTMENT">
                                                            <HeaderStyle CssClass="ems-nowrap" />
                                                            <ItemStyle CssClass="req-text-left ems-wrap req-w-10-pct" />
                                                            
                                                        </asp:BoundField>
                                                        <asp:TemplateField HeaderText="RESULT">
                                                            <ItemStyle CssClass="req-w-10-pct" />
                                                            <ItemTemplate>
                                                                <% if userData_Position.Text = "PM" Then %><asp:RequiredFieldValidator ID="rfvTSCResult" runat="server" ControlToValidate="rblTSCResult" ErrorMessage="[TSC] - No Selected Result" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                                <% End if %>
                                                                <asp:RadioButtonList ID="rblTSCResult" runat="server" RepeatDirection="Horizontal" ValidationGroup="vgFormMain" CssClass="req-w-90-pct">
                                                                    <asp:ListItem Value="N.G.">N.G.</asp:ListItem>
                                                                    <asp:ListItem Value="O.K.">O.K.</asp:ListItem>
                                                                </asp:RadioButtonList>
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:TemplateField HeaderText="Before">
                                                            <ItemStyle CssClass="req-w-10-pct" />
                                                            <ItemTemplate>
                                                                <asp:TextBox ID="tbxTSCActualValue" runat="server" CssClass="css-input100" />
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:TemplateField HeaderText="After">
                                                            <ItemStyle CssClass="req-w-10-pct" />
                                                            <ItemTemplate>
                                                                <asp:TextBox ID="tbxTSCAfterTreatment" runat="server" CssClass="css-input100" />
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:TemplateField HeaderText="Action">
                                                            <ItemStyle CssClass="req-w-10-pct" />
                                                            <ItemTemplate>
                                                                <asp:TextBox ID="tbxTSCAction" runat="server" CssClass="css-input100" />
                                                            </ItemTemplate>
                                                        </asp:TemplateField>
                                                        <asp:TemplateField HeaderText="REMARKS">
                                                            <ItemStyle CssClass="req-w-20-pct" />
                                                            <ItemTemplate>
                                                                <asp:TextBox ID="tbxTSCRemarks" runat="server" CssClass="css-input100" />
                                                            </ItemTemplate>
                                                        </asp:TemplateField>

                                                    </Columns>
                                                    <EditRowStyle CssClass="ems-align-center ems-align-middle" />
                                                    <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
                                                    <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
                                                    <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />
                                                </asp:GridView>
                                            </div>
                                        </asp:Panel>
                                    </div>
                                </td>
                            </tr>
                            <tr>
                                <td></td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpMachineMaintenanceHistory" Visible="False">
            <HeaderTemplate>MAINTENANCE HISTORY</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlMMHistory" runat="server" CssClass="ems-width-100-pct">
                    <div class="req-mb-12px">Machine Maintenance History</div>
                    <asp:Panel ID="Panel4" runat="server" CssClass="ems-width-100-pct req-max-w-100-pct req-min-w-0 req-overflow-x-auto">
                        <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid ems-width-100-pct" DataKeyNames="bmID" PageSize="20" AllowSorting="False" EmptyDataText="No maintenance history found." ShowHeaderWhenEmpty="True">
                            <AlternatingRowStyle CssClass="ems-nowrap" />
                            <Columns>
                                <asp:BoundField DataField="PMCategory" HeaderText="PM Category">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="TesterNo" HeaderText="Tester Number">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="DeviceName" HeaderText="Device Name">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="LOTNo" HeaderText="Lot Number">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="BoxNo" HeaderText="BoxNo">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="RequestedBy" HeaderText="Requested By">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="TimeOfRequest" HeaderText="Date/Time" DataFormatString="{0:yyyy-MM-dd HH:mm:ss}">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-wrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="RepairedByEnd" HeaderText="Repaired By">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="ReqTestNoNG" HeaderText="ReqTestNo NG">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="QAction" HeaderText="QAction">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-wrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="BMCase" HeaderText="BMCase">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="BMTEUnit" HeaderText="BMTEUnit">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="BMPoint" HeaderText="BMPoint">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="BMWorkContent" HeaderText="BMWorkContent">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="BMCause" HeaderText="BMCause">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                                <asp:BoundField DataField="PREVMeasure" HeaderText="PREVMeasure">
                                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                                </asp:BoundField>
                            </Columns>
                            <EditRowStyle CssClass="ems-align-center ems-align-middle" />
                            <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
                            <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
                            <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />
                        </asp:GridView>
                    </asp:Panel>
                    <div class="req-margin-12px-0">
                        <asp:Button ID="btnExportMHExcel" runat="server" CssClass="roundCorner req-w-132px" Text="Export to Excel" />
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpAccreditors" Visible="False">
            <HeaderTemplate>ACCREDITORS</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlAccreditors" runat="server">
                    <div>
                        <table class="css-table">
                            <tr>
                                <td class="css-header">Maintenance Record</td>
                            </tr>
                            <tr>
                                <td>&nbsp;
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table class="nav-justified">
                                        <tr>
                                            <td class="css-td10percent"><strong>Location:</strong></td>
                                            <td class="css-td30percent">
                                                <asp:Label ID="lblMCLocation" runat="server"></asp:Label></td>
                                            <td class="css-td10percent"><strong>Machine No:</strong></td>
                                            <td class="css-td50percent">
                                                <asp:Label ID="lblMCNo" runat="server"></asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td><strong>Request Date:</strong></td>
                                            <td>
                                                <asp:Label ID="lblOccurrenceDate" runat="server"></asp:Label></td>
                                            <td><strong>Device:</strong></td>
                                            <td>
                                                <asp:Label ID="lblDeviceName" runat="server"></asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td><strong>Issuer:</strong></td>
                                            <td>
                                                <asp:Label ID="lblRequestedBy" runat="server"></asp:Label></td>
                                            <td><strong>Lot Number:</strong></td>
                                            <td>
                                                <asp:Label ID="lblLOTNo" runat="server"></asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td><strong>Machine TYpe:</strong></td>
                                            <td class="auto-style29">
                                                <asp:Label ID="lblMCType" runat="server"></asp:Label></td>
                                            <td><strong>Accreditor Checked:</strong></td>
                                            <td>
                                                <asp:Label ID="lblPkgName" runat="server" Visible="False"></asp:Label>
                                                <asp:Label ID="lblAccreditor" runat="server"></asp:Label>
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td>&nbsp;</td>
                            </tr>
                            <tr>
                                <td>
                                    <table class="ems-width-100-pct">

                                        <tr>
                                            <td class="req-w-25-pct">4M Analysis:<!--<asp:RequiredFieldValidator ID="RequiredFieldValidator75" runat="server" ControlToValidate="ddlAccreditorI4MID"  ErrorMessage="[ACCREDITORS] - No Selected 4M Analysis" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--></td>
                                            <td class="req-w-70-pct">
                                                <asp:TextBox runat="server" ID="tbxAccreditorI4MID" CssClass="css-input100" Enabled="False" Visible="False"></asp:TextBox>
                                                <asp:DropDownList ID="ddlAccreditorI4MID" runat="server" ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="1">MAN</asp:ListItem>
                                                    <asp:ListItem Value="2">MACHINE</asp:ListItem>
                                                    <asp:ListItem Value="3">MATERIAL</asp:ListItem>
                                                    <asp:ListItem Value="4">METHOD</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td class="req-w-5-pct">
                                        </tr>
                                        <tr>
                                            <td class="req-w-25-pct">Accreditor Remarks:</td>
                                            <td class="req-w-70-pct">
                                                <asp:TextBox ID="tbxAccreditorRemarks" runat="server" CssClass="css-textarea100 ems-text-danger" Columns="40" Rows="5" TextMode="MultiLine" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="req-w-5-pct">
                                        </tr>
                                       <tr>
                                            <td class="req-w-25-pct"></td>
                                            <td class="req-w-70-pct req-text-left">By:
                                                <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxAccBy"></asp:TextBox>
                                                Date:
                                                <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxAccDate"></asp:TextBox>
                                            </td>
                                            <td class="req-w-5-pct">
                                                
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="req-w-25-pct">Sect. Manager Remarks:</td>
                                            <td class="req-w-70-pct">
                                                <asp:TextBox ID="tbxSectRemarks" runat="server" CssClass="css-textarea100 req-color-blue" Columns="40" Rows="5" TextMode="MultiLine" ValidationGroup="vgFormMain" Enabled="False"></asp:TextBox>
                                            </td>
                                            <td class="req-w-5-pct">
                                        </tr>
                                        <tr>
                                            <td class="req-w-25-pct"></td>
                                            <td class="req-w-70-pct req-text-left">By:
                                                <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxSectBy"></asp:TextBox>
                                                Date:
                                                <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxSectDate"></asp:TextBox>
                                            </td>
                                            <td class="req-w-5-pct">
                                                
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="req-w-25-pct">Dept. Manager Remarks:</td>
                                            <td class="req-w-70-pct">
                                                <asp:TextBox ID="tbxDeptManager" runat="server" CssClass="css-textarea100 req-color-violet" Columns="40" Rows="5" TextMode="MultiLine" ValidationGroup="vgFormMain" Enabled="false"></asp:TextBox>
                                            </td>
                                            <td class="req-w-5-pct">
                                        </tr>
                                        <tr>
                                            <td class="req-w-25-pct"></td>
                                            <td class="req-w-70-pct req-text-left">By:
                                                <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxDeptBy"></asp:TextBox>
                                                Date:
                                                 <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxDeptDate"></asp:TextBox>
                                            </td>
                                            <td class="req-w-5-pct">
                                               
                                            </td>
                                        </tr>
                                        <tr>
                                            <td class="req-w-15-pct">T.E Reply:
                                                <% if (Me.lblBMStatusID.Text = "12" Or Me.userData_Position.Text = "TE") Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator77" runat="server" ControlToValidate="tbxAccreditorPMReply" ErrorMessage="[ACCREDITORS] - PM Remarks Field is Empty" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                                                <% End if %></td>
                                            <td class="req-w-70-pct">
                                                <asp:TextBox ID="tbxAccreditorPMReply" runat="server" CssClass="css-textarea100" Columns="40" Rows="5" TextMode="MultiLine" Enabled="False" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                            <td class="req-w-15-pct">
                                        </tr>
                                         <tr>
                                            <td class="req-w-25-pct"></td>
                                            <td class="req-w-70-pct req-text-left">By:
                                                <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxTEBy"></asp:TextBox>
                                                Date:
                                                <asp:TextBox runat="server" CssClass="css-input801" Enabled="False" ID="tbxTEDate"></asp:TextBox>
                                            </td>
                                            <td class="req-w-5-pct">
                                                
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td>&nbsp;
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table class="css-table">
                                        <tr>
                                            <td class="css-td20percent">&nbsp;</td>
                                            <td class="auto-style5">In-Charge</td>
                                            <td class="css-td60percent">T.E</td>
                                        </tr>
                                        <tr>
                                            <td>Classfication:<asp:RequiredFieldValidator ID="RequiredFieldValidator67" runat="server" ControlToValidate="ddlAcceditorBMCategory" ErrorMessage="[ACCREDITORS] - No Selected Category" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAcceditorBMCategory" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxAccreditorBMCategory" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>
                                        <%-- <tr>
                                            <td>BM Content:<asp:RequiredFieldValidator ID="RequiredFieldValidator68" runat="server" ControlToValidate="ddlAccBMContentID" ErrorMessage="[ACCREDITORS] - No Selected BM Content" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAccBMContentID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxAccBMContentID" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>--%>
                                        <tr>
                                            <td>BM Case:<asp:RequiredFieldValidator ID="RequiredFieldValidator69" runat="server" ControlToValidate="ddlAccRequestItem" ErrorMessage="[ACCREDITORS] - No Selected Case" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAccRequestItem" runat="server" CssClass="form-control input-sm css-input80" ValidationGroup="vgFormMain">
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxAccRequestItem" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>
                                        <tr>
                                            <td>BM Unit:<asp:RequiredFieldValidator ID="RequiredFieldValidator70" runat="server" ControlToValidate="ddlACCBMUnitID" ErrorMessage="[ACCREDITORS] - No Selected M/C Unit" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlACCBMUnitID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain" AutoPostBack="True">
                                                </asp:DropDownList>
                                                <br />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxACCBMUnitID" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>
                                        <!--<tr>
                                            <td>M/C Unit Specific:</td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMUnitSpciID" runat="server" CssClass="css-combobox80">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxBMUnitSpciID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>-->
                                        <tr>
                                            <td>BM Point:<asp:RequiredFieldValidator ID="RequiredFieldValidator71" runat="server" ControlToValidate="ddlBMACCPointID" ErrorMessage="[ACCREDITORS] - No Selected Position" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCPointID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                </asp:DropDownList>
                                                <br />
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxBMACCPointID" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>
                                        <tr>
                                            <td>Work Content:<asp:RequiredFieldValidator ID="RequiredFieldValidator72" runat="server" ControlToValidate="ddlBMACCWorkContentID" ErrorMessage="[ACCREDITORS] - No Selected Work Content" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCWorkContentID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxBMACCWorkContentID" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>
                                        <tr>
                                            <td>BM Cause:<asp:RequiredFieldValidator ID="RequiredFieldValidator73" runat="server" ControlToValidate="ddlBMACCCauseID" ErrorMessage="[ACCREDITORS] - No Selected Cause" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCCauseID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain" AutoPostBack="True" OnSelectedIndexChanged="ddlBMACCCauseID_SelectedIndexChanged">
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxBMACCCauseID" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>
                                        <!--<tr>
                                            <td>Cause Specific:</td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCCauseSpeciID" runat="server" CssClass="css-combobox80">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxBMACCCauseSpeciID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>-->
                                        <tr>
                                            <td>Preventive Meassure:<asp:RequiredFieldValidator ID="RequiredFieldValidator74" runat="server" ControlToValidate="ddlACCPrevMeasureID" ErrorMessage="[ACCREDITORS] - No Selected Re-Occur" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlACCPrevMeasureID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <asp:TextBox ID="tbxACCPrevMeasureID" runat="server" CssClass="css-input80" Enabled="False" /></td>
                                        </tr>
                                        <tr>
                                            <td>BM Lot Judgement is clearly identified?:
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator5" runat="server" ControlToValidate="ddlAcredINSPN" ErrorMessage="[ACCREDITORS] - No Selected INSPN Related BM" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" CssClass="ems-text-danger">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAcredINSPN" runat="server" CssClass="css-combobox80">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                    <asp:ListItem>N/A</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td>
                                                <%--     <asp:TextBox ID="tbxACCbmID" runat="server" CssClass="css-input80" Enabled="False" Visible="False" />
                                                <asp:TextBox ID="tbxAcredINSPN" runat="server" CssClass="css-input80" Enabled="False" /></td>--%>
                                        </tr>

                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td></td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </ContentTemplate>
        </ajaxToolkit:TabPanel>


    </ajaxToolkit:TabContainer>



    <ajaxToolkit:ModalPopupExtender ID="mpeGLInvalidOPReq" runat="server" TargetControlID="btnGLInvalidOPReq" PopupControlID="ModalPanel_GLInvalidOPReeq" OkControlID="lblGLInvalidReason" CancelControlID="btnDummyClose" X="450" Y="200" DropShadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_GLInvalidOPReeq" runat="server">
        <div class="req-w-400px req-h-200px req-pad-2px req-bg-lightgray">
            <table class="ems-width-100-pct">
                <tr>
                    <td class="req-h-35px req-bg-black req-pad-1px-7px-1px-4px">
                        <span class="glyphicon glyphicon-question-sign ems-text-inverse"></span>&nbsp;<strong class="ems-text-inverse">INVALID REQUEST</strong>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-middle req-pad-1px-7px-1px-4px">
                        <asp:Label runat="server" ID="lblGLInvalidReason" Text="Reason: "></asp:Label>
                        <%--<asp:RequiredFieldValidator ID="RequiredFieldValidator78" runat="server" ControlToValidate="tbxGLInvalidReason" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalGLtoPM">*</asp:RequiredFieldValidator>--%>
                        <asp:TextBox ID="tbxGLInvalidReason" runat="server" CssClass="tbxform req-w-250px" ValidationGroup="vgModalGLtoPM"></asp:TextBox>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-center">
                        <asp:Button ID="btnGLInvalidOPReqOK" runat="server" Text="CONFIRM" OnClientClick="return DoValidateForm('vgModalGLtoPM');" CssClass="req-w-100px req-h-40px" />
                        <asp:Button ID="btnDummyClose" runat="server" Text="CANCEL" CssClass="req-w-100px req-h-40px" />
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
            </table>
        </div>

    </asp:Panel>

    <ajaxToolkit:ModalPopupExtender ID="mpePMApproveGLOPReq" runat="server" TargetControlID="cbtnPMApproveGLOPReq_Invalid" PopupControlID="ModalPanel_cbtnPMApproveGLOPReq_Invalid" OkControlID="OKButton_cbtnPMApproveGLOPReq_Invalid" X="450" Y="200" DropShadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_cbtnPMApproveGLOPReq_Invalid" runat="server">
        <div class="req-w-400px req-h-200px req-pad-2px req-bg-lightgray">
            <table class="ems-width-100-pct">
                <tr>
                    <td class="req-h-35px req-bg-black req-pad-1px-7px-1px-4px">
                        <span class="glyphicon glyphicon-question-sign ems-text-inverse"></span>&nbsp;<strong class="ems-text-inverse">INVALID REQUEST</strong><br>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-middle req-pad-1px-7px-1px-4px">
                        <asp:Label runat="server" ID="Label1" Text="Reason: "></asp:Label><asp:RequiredFieldValidator ID="RequiredFieldValidator79" runat="server" ControlToValidate="tbPMInvalidReason" ErrorMessage="* Field is Empty" SetFocusOnError="True" ValidationGroup="vgModalPMtoGLOP" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                        <asp:TextBox ID="tbPMInvalidReason" runat="server" CssClass="tbxform req-w-250px" ValidationGroup="vgModalPMtoGLOP"></asp:TextBox>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-center">
                        <asp:Button ID="btnConfirmStartPM_Invalid" runat="server" CssClass="roundCorner req-w-100px req-h-40px" Text="Confirm" OnClientClick="return DoValidateForm('vgModalPMtoGLOP');" />
                        <asp:Button ID="OKButton_cbtnPMApproveGLOPReq_Invalid" runat="server" Text="Close" CssClass="req-w-100px req-h-40px" />
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
            </table>
        </div>

    </asp:Panel>

    <ajaxToolkit:ModalPopupExtender ID="mpePEApprovePMTurnover" runat="server" TargetControlID="cbtnPEApprovePMTurnover" PopupControlID="ModalPanel_cbtnPEApprovePMTurnover" OkControlID="OKButton_cbtnPEApprovePMTurnover" X="450" Y="200" DropShadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_cbtnPEApprovePMTurnover" runat="server">
        <div class="req-w-500px req-h-200px req-pad-2px req-bg-lightgray">
            <table class="ems-width-100-pct">
                <tr>
                    <td class="req-h-35px req-bg-black req-pad-1px-7px-1px-4px">
                        <span class="glyphicon glyphicon-question-sign ems-text-inverse"></span>&nbsp;<strong class="ems-text-inverse">CONFIRM REQUEST</strong><br>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-middle req-pad-1px-7px-1px-4px">
                        <asp:RadioButtonList ID="rblisValidRequest" runat="server" AutoPostBack="True" RepeatDirection="Horizontal">
                            <asp:ListItem Selected="True" Value="Valid">Valid Request</asp:ListItem>
                            <asp:ListItem Value="Invalid">Invalid Request</asp:ListItem>
                        </asp:RadioButtonList>
                    </td>
                </tr>
                <tr>
                    <td class="ems-align-middle req-pad-1px-7px-1px-4px">
                        <asp:Label runat="server" ID="Label2" Text="Reason: "></asp:Label><%if (rblisValidRequest.SelectedValue = "Invalid") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator80" runat="server" ControlToValidate="tbxPEConfirmPMTurnoverReason" ErrorMessage="* Field is Empty" SetFocusOnError="True" ValidationGroup="vgModalPETurnoverPM" CssClass="ems-text-danger">*</asp:RequiredFieldValidator><% end If %>
                        <asp:TextBox ID="tbxPEConfirmPMTurnoverReason" runat="server" CssClass="tbxform req-w-250px" Enabled="False" ValidationGroup="vgModalPETurnoverPM"></asp:TextBox>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-center">
                        <asp:Button ID="btnPEConfirmPMTurnover" runat="server" CssClass="roundCorner req-w-100px req-h-40px" Text="Confirm" OnClientClick="return DoValidateForm('vgModalPETurnoverPM');" ValidationGroup="vgModalPETurnoverPM" />
                        <asp:Button ID="Button2" runat="server" CssClass="roundCorner req-w-100px req-h-40px" Text="Void" OnClientClick="return DoValidateForm('vgModalPETurnoverPM');" ValidationGroup="vgModalPETurnoverPM" Visible="False" />
                        <asp:Button ID="btnPETurnoverToPM" runat="server" CssClass="roundCorner req-w-130px req-h-40px" Text="Turnover to PM" OnClientClick="return askConfirm('You are about to turnover this request, do you want to continue?')" />
                        <asp:Button ID="OKButton_cbtnPEApprovePMTurnover" runat="server" Text="Close" CssClass="req-w-100px req-h-40px" />
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
            </table>
        </div>

    </asp:Panel>

    <ajaxToolkit:ModalPopupExtender ID="mpePMConfirmPEDone" runat="server" TargetControlID="cbtnPMConfirmPEDone" PopupControlID="ModalPanel_cbtnPMConfirmPEDone" OkControlID="OKButton_cbtnPMConfirmPEDone" X="500" Y="300" />
    <asp:Panel ID="ModalPanel_cbtnPMConfirmPEDone" runat="server" CssClass="req-w-2500px">
        ValidationGroup
        <div>
            <table class="req-bg-lightgray">
                <tr>
                    <td class="ems-height-30 req-bg-skyblue"><strong>Confirm Request</strong><br>
                    </td>
                </tr>
                <tr>
                    <td>
                        <asp:RadioButtonList ID="RadioButtonList18" runat="server" AutoPostBack="True" RepeatDirection="Horizontal">
                            <asp:ListItem Selected="True">Valid Request</asp:ListItem>
                            <asp:ListItem>Invalid Request</asp:ListItem>
                        </asp:RadioButtonList>
                    </td>
                </tr>
                <tr>
                    <td class="ems-align-middle">
                        <asp:Label runat="server" ID="Label3" Text="Reason: "></asp:Label>
                        <asp:TextBox ID="TextBox61" runat="server" CssClass="tbxform req-w-250px"></asp:TextBox>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td>
                        <asp:Button ID="btnPMConfirmPEDone" runat="server" CssClass="roundCorner" Text="Confirm" OnClientClick="return askConfirm('You are about to confirm this request, do you want to continue?')" />
                        <asp:Button ID="Button3" runat="server" CssClass="roundCorner" Text="Void" OnClientClick="return askConfirm('You are about to void this request, do you want to continue?')" Visible="False" />
                        <asp:Button ID="btnPMReturnToPE" runat="server" CssClass="roundCorner" Text="Return to PE" OnClientClick="return askConfirm('You are about to return this request, do you want to continue?')" />
                        <asp:Button ID="OKButton_cbtnPMConfirmPEDone" runat="server" Text="Close" />
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
            </table>
        </div>

    </asp:Panel>

    <ajaxToolkit:ModalPopupExtender ID="mpeGLResolvedOPReq" runat="server" TargetControlID="cbtnGLResolvedOPReq" PopupControlID="ModalPanel_GLResolved" OkControlID="btnCloseGLRes" X="450" Y="200" DropShadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_GLResolved" runat="server">
        <div class="req-w-400px req-h-250px req-pad-2px req-bg-lightgray">
            <table class="ems-width-100-pct">
                <tr>
                    <td class="req-h-35px req-bg-black req-pad-1px-7px-1px-4px">
                        <span class="glyphicon glyphicon-question-sign ems-text-inverse"></span>&nbsp;<strong class="ems-text-inverse">OCAP RESOLVED</strong><br>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="req-valign-top req-pad-1px-7px-1px-4px">GL Comment: 
                        <%--<asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" ControlToValidate="tbxGLComment" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgGLResolved">*</asp:RequiredFieldValidator>--%>
                        <asp:TextBox ID="tbxGLComment" runat="server" CssClass="tbxform req-w-260px" ValidationGroup="vgGLResolved" Rows="4" TextMode="MultiLine"></asp:TextBox>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-center">
                        <asp:Button ID="btnConfGLResolved" runat="server" CssClass="roundCorner req-w-100px req-h-40px" Text="Confirm" OnClientClick="return DoValidateForm('vgGLResolved');" />
                        <asp:Button ID="btnCloseGLRes" runat="server" Text="Close" CssClass="req-w-100px req-h-40px" />
                    </td>
                </tr>
            </table>
        </div>

    </asp:Panel>

    <ajaxToolkit:ModalPopupExtender ID="mpeTEtoGL" runat="server" TargetControlID="cbtnReturnToPDGL" PopupControlID="ModalPanel_TEtoGL" OkControlID="btnCloseTEtoGL" X="450" Y="200" DropShadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_TEtoGL" runat="server" Visible="false">
        <div class="req-w-400px req-h-250px req-pad-2px req-bg-lightgray">
            <table class="ems-width-100-pct">
                <tr>
                    <td class="req-h-35px req-bg-black req-pad-1px-7px-1px-4px">
                        <span class="glyphicon glyphicon-question-sign ems-text-inverse"></span>&nbsp;<strong class="ems-text-inverse">RETURN TO PD GL REMARKS</strong><br>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="req-valign-top req-pad-1px-7px-1px-4px">TE Comment:
                        <asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server" ControlToValidate="tbxTEtoGL" ErrorMessage="* Field is Empty" SetFocusOnError="True" ValidationGroup="vgTEtoGL" CssClass="ems-text-danger">*</asp:RequiredFieldValidator>
                        <asp:TextBox ID="tbxTEtoGL" runat="server" CssClass="tbxform req-w-260px" ValidationGroup="vgTEtoGL" Rows="4" TextMode="MultiLine"></asp:TextBox>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td class="ems-align-center">
                        <asp:Button ID="btnProTEtoGL" runat="server" CssClass="roundCorner req-w-100px req-h-40px" Text="Confirm" OnClientClick="return DoValidateForm('vgTEtoGL');" />
                        <asp:Button ID="btnCloseTEtoGL" runat="server" Text="Close" CssClass="req-w-100px req-h-40px" />
                    </td>
                </tr>
            </table>
        </div>
    </asp:Panel>
    <br />
    <div class="req-float-left">
        <asp:Button ID="btnPrevPage" runat="server" Text="Previous Page" OnClientClick="PrevPage(); return false" CssClass="req-w-105px" />
    </div>
    <div class="req-float-right">
        <asp:Button ID="btnNextPage" runat="server" Text="Next Page" OnClientClick="NextPage(); return false" UseSubmitBehavior="False" CssClass="req-w-105px" />
    </div>
    <div class="ems-align-center">
        <asp:Button ID="cbtnReturnToPDGL" runat="server" Text="Return To PD GL" Visible="False" CssClass="req-w-205px" />
        <asp:Button ID="cbtnPMConfirmPEDone" runat="server" Text="Approve" Visible="False" CssClass="req-w-205px" />
        <asp:Button ID="cbtnPEApprovePMTurnover" runat="server" Text="Approve" Visible="False" CssClass="req-w-205px" />
        <asp:Button ID="cbtnGLResolvedOPReq" runat="server" Text="RESOLVED" OnClientClick="return askConfirm('You are about to confirm this request as Resolved, do you want to continue?');" Visible="False" ValidationGroup="vgFormMain" CssClass="req-w-205px" />


        <asp:Button ID="cbtnGLApproveOPReq" runat="server" Text="PROCEED" OnClientClick="return Validate();" Visible="False" ValidationGroup="vgFormMain" CssClass="req-w-205px" />
        <asp:Button ID="btnGLInvalidOPReq" runat="server" CssClass="roundCorner req-w-205px" Text="INVALID REQUEST" Visible="False" CausesValidation="False" />
        <asp:Button ID="cbtnPMApproveGLOPReq" runat="server" Text="APPROVE" OnClientClick="return validateIsHandlingBM();" Visible="False" CssClass="req-w-205px" />
        <asp:Button ID="cbtnPMApproveGLOPReq_Invalid" runat="server" Text="INVALID REQUEST" Visible="False" CausesValidation="false" CssClass="req-w-205px" />
        <asp:Button ID="btnPMSaveData" runat="server" CssClass="roundCorner req-w-205px" Text="SAVE BM DETAILS" Visible="False" OnClientClick="return askConfirm('You are about to save this BM Data, do you want to continue?')" />
        <asp:Button ID="btnPMEndRepair" runat="server" CssClass="roundCorner req-w-205px" Text="END REPAIR" Visible="False" OnClientClick="return Validate();" />
        <asp:Button ID="btnPMTurnovertoPE" runat="server" CssClass="roundCorner req-w-205px" Text="TURNOVER TO PE" Visible="False" OnClientClick="return askConfirm('You are about to turnover this request to PE, do you want to continue?')" />
        <asp:Button ID="btnGLConf" runat="server" CssClass="roundCorner req-w-205px" Text="For GL Confirmation" Visible="False" OnClientClick="return Validate();" ValidateRequestMode="Enabled" />
        <asp:Button ID="btnGLConfirmPMDone" runat="server" CssClass="roundCorner req-w-205px" Text="Confirmed PM Done" Visible="False" OnClientClick="return Validate();" />

        <asp:Button ID="btnGLReturntoPM" runat="server" CssClass="roundCorner req-w-205px" Text="Return to TE" Visible="False" OnClientClick="return askConfirm('You are about to return this request, do you want to continue?')" />
        <asp:Button ID="btnPMIConfirmedDone" runat="server" CssClass="roundCorner req-w-205px" Text="ACCREDITOR CONFIRM" Visible="False" OnClientClick="return Validate();" />

         <asp:Button ID="btnSMICheck" runat="server" CssClass="roundCorner req-w-205px" Text="FOR AOPEN CHECK" Visible="False" OnClientClick="return Validate();" />
           <asp:Button ID="btnSMIConfirm" runat="server" CssClass="roundCorner req-w-205px" Text="AOPEN CONFIRM" Visible="False" OnClientClick="return Validate();" />
           <asp:Button ID="btnSMIReturnToTE" runat="server" CssClass="roundCorner req-w-205px" Text="AOPEN RETURN TO ACCRED" Visible="False" OnClientClick="return Validate();" />

         <asp:Button ID="btnDMIConfirm" runat="server" CssClass="roundCorner req-w-205px" Text="DEPT MAN CONFIRM" Visible="False" OnClientClick="return Validate();" />

        <asp:Button ID="btnPESaveData" runat="server" CssClass="roundCorner req-w-205px req-h-26px" Text="SAVE BM DETAILS" Visible="False" OnClientClick="return askConfirm('You are about to save this BM Data, do you want to continue?')" />
        <asp:Button ID="btnPEEndRepair" runat="server" CssClass="roundCorner req-w-205px" Text="END REPAIR" Visible="False" OnClientClick="return Validate();" ValidationGroup="vgFormMain" OnClick="btnPEEndRepair_Click" />

        <% If lblTurnover.Text = "EE" Or lblTurnover.Text = "PE" Then %>
        <asp:Button ID="btnPETurnovertoCellcon" runat="server" CssClass="roundCorner req-w-205px" Text="TURNOVER TO CELLCON" Visible="False" OnClientClick="return askConfirm('You are about to turnover this request to CELLCON Group, do you want to continue?')" OnClick="btnPETurnovertoCellcon_Click" />
        <asp:Button ID="btnPETurnovertoNinshiki" runat="server" CssClass="roundCorner req-w-205px" Text="TURNOVER TO NINSHIKI" Visible="False" OnClientClick="return askConfirm('You are about to turnover this request to NINSHIKI Group, do you want to continue?')" OnClick="btnPETurnovertoNinshiki_Click" />
        <%End If%>
        <% If lblTurnover.Text = "CC" Or lblTurnover.Text = "VIS" Then %>
        <asp:Button ID="btnPESTurnovertoEE" runat="server" CssClass="roundCorner req-w-205px" Text="TURNOVER TO EE" Visible="False" OnClientClick="return askConfirm('You are about to turnover this request to EE Group, do you want to continue?')" OnClick="btnPESTurnovertoEE_Click" />
        <% End if %>

        <asp:Button ID="btnStartRepair" runat="server" CssClass="roundCorner req-w-136px" Text="Start Repair" Visible="False" />
        <asp:Button ID="btnEndRepair" runat="server" CssClass="roundCorner req-w-136px" Text="End Repair" Visible="False" />
        <asp:Button ID="btnStartMonitoring" runat="server" CssClass="roundCorner req-w-161px" Text="Start Monitoring" Visible="False" />

        <asp:Button ID="btnTEretSktPDGL" runat="server" CssClass="roundCorner req-w-161px" Text="SOCKET PD ON-HOLD BM" OnClientClick="return askConfirm('You are about to SOCKET PD ON-HOLD this BM, do you want to continue?');" Visible="False" />

        <asp:Button ID="btnEndMonitoring" runat="server" CssClass="roundCorner req-w-161px" Text="End Monitoring" Visible="False" />
        <asp:Button ID="btnConfirmRestart" runat="server" CssClass="roundCorner req-w-161px" Text="Confirm/Restart" Visible="False" />
        <asp:Button ID="btnReturnToPM" runat="server" CssClass="roundCorner req-w-161px" Text="Return to TE" Visible="False" />
        <asp:Button ID="btnForICApproval" runat="server" CssClass="roundCorner req-w-241px" Text="For In-Charge Approval" Visible="False" />
        <asp:Button ID="btnApprove" runat="server" CssClass="roundCorner req-w-132px" Text="Approve" Visible="False" />
        <asp:Button ID="btnSave" runat="server" CssClass="roundCorner req-w-132px" Text="Save" Visible="False" />
        <asp:Button ID="btnTurnover" runat="server" CssClass="roundCorner req-w-132px" Text="Turnover" Visible="False" />

        <asp:Button ID="btnPrintPDF" runat="server" CssClass="roundCorner req-w-164px" Text="Print BM as PDF" Visible="False" CausesValidation="False" />
        <asp:Button ID="btnPrintExcel" runat="server" CssClass="roundCorner req-w-164px" Text="Print BM as Excel" Visible="False" CausesValidation="False" OnClick="btnPrintExcel_Click" />
        <asp:Button ID="btnPrintEMPDF" runat="server" CssClass="roundCorner req-w-164px" Text="Print Evidence as PDF" Visible="False" CausesValidation="False" OnClick="btnPrintEMPDF_Click" />
        <asp:Button ID="btnPrintEMExcel" runat="server" CssClass="roundCorner req-w-164px" Text="Print Evidence as Excel" Visible="False" CausesValidation="False" OnClick="btnPrintEMExcel_Click" />

        <asp:Button ID="btnAccRetPM" runat="server" CssClass="roundcorner req-w-164px" Text="Return to TE" Visible="False" OnClientClick="return Validate();" CausesValidation="False" />
        <asp:Button ID="btnPMRetAcc" runat="server" CssClass="roundcorner req-w-164px" Text="Return to Accreditor" Visible="False" OnClientClick="return Validate();" CausesValidation="False" />
        <asp:Button ID="btnTPM" runat="server" CssClass="req-w-107px" Text="For PM" Visible="False" />

        <asp:Button ID="btnUploadEvidence" runat="server" CssClass="roundCorner req-w-132px" Text="UPLOAD" Visible="False" />

        <asp:Button ID="btnOnHold" runat="server" CssClass="roundCorner req-w-132px" Text="ON-HOLD BM" Visible="False" OnClick="btnOnHold_Click" OnClientClick="return askConfirm('You are about to ON-HOLD this BM, do you want to continue?');" />
        <asp:Button ID="btnContinue" runat="server" CssClass="roundCorner req-w-182px" Text="CONTINUE BM" Visible="False" OnClick="btnContinue_Click" OnClientClick="return askConfirm('You are about to CONTINUE ON-HOLD BM, do you want to continue?');" />

        <asp:Button ID="btnConfirmPERepairDone" runat="server" CssClass="roundCorner" Text="CONFIRM PE REPAIR DONE" Visible="False" OnClientClick="return askConfirm('You are about to Confirm PE Repair is Done, do you want to continue?')" OnClick="btnConfirmPERepairDone_Click" />
        <asp:Button ID="btnChangeCurrentPE" runat="server" CssClass="roundCorner" Text="CHANGE CURRENT PE" Visible="False" OnClientClick="return askConfirm('You are about to change Current PE, do you want to continue?')" OnClick="btnChangeCurrentPE_Click" />
        <asp:Button ID="btnSaveComment" runat="server" CssClass="roundCorner req-w-205px req-h-26px" Text="SAVE COMMENT" Visible="False" OnClientClick="return askConfirm('You are about to save this comment, do you want to continue?')" />

    </div>



    <script type="text/javascript">
        function Validate() {
            if (Page_ClientValidate()) {
                return confirm('Please confirm the said request, do you want to continue?');
            }
            Alert("Please check all TAB due to some fields are missing");
            return false;
        }

        function DoValidateForm(vForm) {
            if (Page_ClientValidate(vForm)) {
                return confirm('Please confirm the said request, do you want to continue?');
            } else {
                Alert("Please check all TAB's due to some fields are missing");
            }
            return false;
        }

        function setFocusTOQRCode() {
            alert("how")
            var textbox = document.getElementById("tbxAcceptQRCode");
            textbox.focus();
            textbox.scrollIntoView();
        }

        function setinAccountNo() {
            //document.getElementById("tbxGLJudgment").value = Me.inAccountNo;

            var selectedValue = document.getElementById("tbxGLJudgment").value;
            Alert("TESTING:   " + selectedValue);
        }
    </script>
    <div class="modal fade" tabindex="-1" role="dialog" id="modalImage">
        <div class="modal-dialog" role="document">
            <div class="modal-content">
                <div class="modal-header">
                    <div class="req-float-left">
                        <h5 class="modal-title"><strong>Evidence Making</strong></h5>
                    </div>
                    <div class="req-float-right">
                        <button type="button" class="close" data-dismiss="modal" aria-label="Close">
                            <span aria-hidden="true">&times;</span>
                        </button>
                    </div>
                </div>
                <div class="modal-body">
                    <div class="ems-width-100-pct req-ml-10px">
                        <asp:Image ID="mdlImageEM" runat="server" CssClass="req-h-500px req-w-550px" />
                    </div>
                </div>
            </div>
        </div>
    </div>
</asp:Content>
