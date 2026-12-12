<%@ Page Title="eRequest" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="eRequest.aspx.vb" Inherits="eMaintenanceSystem.eRequest_TE" EnableEventValidation="false" %>

<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>

 <%--Sir Migz updated Source Code 2/8/2021 Based Copy--%>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    <h2>&nbsp;<asp:Label id="userData_Position" runat="server" /> Request</h2>
    <p>Your are under <asp:Label id="userData_Location" runat="server" /> <asp:Label id="userData_Process" runat="server" /> Process.</p>  
    <asp:HiddenField ID="hfLocation" runat="server" />
    <table style="width: 100%">
        <tr>
            <td style="width: 30%">
                <asp:Label runat="server" ID="iSpecialDevice" Visible="false" Text="[SPECIAL DEVICE]" ForeColor="Blue" Font-BolD="true" Font-Size="X-Large"/>
            </td>
            <td style="text-align: center" >
                <asp:Label ID="lblSkill" runat="server" ForeColor="Blue" Font-BolD="True"  Font-Size="X-Large"/>
            </td>
        </tr>
    </table>

    <asp:ValidationSummary runat="server" ShowMessageBox="true" ShowSummary="false" />
    <style type="text/css">
        
        input[type=”text”] { 
            max-width: 1000px;   
        }
        .ajax__tab_header :nth-child(11){
            float: right !important;
        }
        .css-input10 {
            padding: 1px;
            border: thin solid #ccc;
            width: 10%
        }

        .css-input20 {
            padding: 1px;
            border: thin solid #ccc;
            width: 20%
        }
        .css-input20_ {
            padding-bottom: 5px;
            margin-bottom: 8px;
            border: thin solid #ccc;
            width: 155px;
        }
        css-input20_1 {
            border: thin solid #ccc;
            width: 155px;
        }
        .css-input_B_50 {
            padding: 1px;
            border: medium solid #ccc;
            width: 50%
        }

        .css-input50 {
            padding: 1px;
            border: thin solid #ccc;
            width: 50%
        }

        .css-input501 {
            padding: 1px;
            border: thin solid #ccc;
            width: 5%
        }

        .css-input50px {
            padding: 1px;
            border: thin solid #ccc;
            width: 35px;
            text-align: center;
        }

        .Text-Center {
            text-align: center;
            width: 30px;
        }

        .css-input60 {
            padding: 1px;
            border: thin solid #ccc;
            width: 60%
        }

        .css-input70 {
            padding: 1px;
            border: thin solid #ccc;
            width: 70%
        }

        .css-input80 {
            padding: 1px;
            border: thin solid #ccc;
            width: 80%;
            min-width: 80%
        }

        .css-input90 {
            padding: 1px;
            border: thin solid #ccc;
            min-width: 90%;
            max-width: none;
            width: 90%
        }

        .css-input95 {
            padding: 1px;
            border: thin solid #ccc;
            min-width: 90%;
            max-width: none;
            width: 95%
        }

        .css-input90_cn {
            padding: 1px;
            border: thin solid #ccc;
            min-width: 90%;
            max-width: none;
            width: 90%;
        }

        .css-input100 {
            padding: 1px;
            border: thin solid #ccc;
            max-width: none;
            width: 100%
        }

        .btnRoundRad {
            border-radius: 10px 10px;
            box-shadow: none;
            border-color: none;
        }

        .css-combobox40 {
            padding: 1px;
            border: thin solid #ccc;
            width: 40%
        }

        .css-combobox50 {
            padding: 1px;
            border: thin solid #ccc;
            width: 50%
        }

        .css-combobox80 {
            padding: 1px;
            border: thin solid #ccc;
            width: 80%;
            min-width: 80%
        }

        .css-combobox100 {
            padding: 1px;
            border: thin solid #ccc;
            width: 80%
        }
        .css-combobox27 {
            padding: 1px;
            border: thin solid #ccc;
            width: 37%
        }

        .css-combobox35 {
            padding: 1px;
            border: thin solid #ccc;
            width: 48%
        }

        .css-textarea100 {
            padding: 1px;
            border: thin solid #ccc;
            width: 100%
        }

        .css-td5percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 5%;
            height: 30px;
        }

        .css-td10percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 10%;
            height: 30px;
        }

        .css-td20percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 20%;
            height: 30px;
        }

        .css-td30percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 20%;
            height: 30px;
        }

        .css-td40percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 40%;
            height: 30px;
        }

        .css-td50percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 50%;
            height: 30px;
        }

        .css-td60percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 20%;
            height: 30px;
        }

        .css-td70percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 20%;
            height: 20px;
        }

        .css-td80percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 80%;
            height: 30px;
        }

        .css-td90percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 90%;
            height: 30px;
        }

        .css-td100percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 100%;
            height: 30px;
         }

        .css-header {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: medium;
            text-decoration: underline;
            height: 27px;            
        }

        .css-midheader {
            text-align: center;
        }

        .auto-style1 {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 40%;
            height: 30px;
        }

        .css-table {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 100%;
        }

        .css-tablewBorder {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 100%;
            border:1px solid #DDD;  
        }

        .css-tablewBorder60 {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 60%;
            border:1px solid #DDD;
            height: 38px;
        }

        .css-tablewBorder td 
        { 
            padding: 2px; 

        }

        .css-table td {
            height: 30px;
        }

        .css-table80 {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 80%;
        }
        .css-table80 td {
            height: 30px;
        }

        .css-normalfont {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            font-weight: normal;
        }

        .css-space label {
            margin-left: 2px;
            margin-right: 10px;
        }

        .css-table-01 {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 100%;
        }
        
        .css-table-01 td {
            height: 30px;
            border: 1px solid lightgray;
            padding: 5px;
        }

        .css-nocolor {
            border: none;
            color: #ffffff;
            font-size: 0;
            line-height: 0;
        }
        
        .modalBackground 
        {
            height:100%;
            background-color:#EBEBEB;
            filter:alpha(opacity=70);
            opacity:0.7;
        }
        
        .auto-style2 {
            height: 193px;
        }
        
        .auto-style3 {
            height: 20px;
        }
        
        .auto-style4 {
            width: 33%;
        }
        .auto-style5 {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 33%;
            height: 30px;
        }
        
        .auto-style8 {
            height: 32px;
        }
        .auto-style9 {
            text-align: center;
            height: 32px;
        }
        
        .auto-style10 {
            height: 30px;
            text-align: center;
        }
        
        .auto-style11 {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 20%;
            height: 31px;
        }
        .auto-style12 {
            height: 31px;
        }
        
        .auto-style13 {
            height: 30px;
            text-align: left;
        }
        
        .auto-style14 {
            height: 30px;
            text-align: left;
            font-size: x-small;
            color: #CC0000;
        }
        
        .auto-style16 {
            font-size: x-small;
            color: #CC0000;
        }
        
        .auto-style17 {
            height: 30px;
            text-align: left;
            font-size: xx-small;
        }
        
        .auto-style18 {
            height: 20px;
            text-align: center;
        }
        
        .auto-style19 {
            height: 30px;
        }
        
        .auto-style20 {
            font-size: xx-small;
        }
        
        .auto-style22 {
            font-size: x-small;
            color: #FF0000;
        }
        
        .auto-style23 {
            width: 65%;
            height: 31px;
        }
        .auto-style24 {
            text-align: center;
            width: 15%;
            height: 31px;
        }
        
        .auto-style25 {
            color: #FF0000;
        }
        
        .auto-style26 {
            text-align: center;
            height: 31px;
        }
        .auto-style27 {
            width: 17%;
        }
        .auto-style28 {
            width: 8%;
        }
        
        </style>
    
    <script type="text/javascript">
        var launch = false;
        function launchModal() 
        {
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

        function set4M_Cause() {
            if (document.getElementById('<%=ddCauseOptions.ClientID%>').value == "OTHER") {
                document.getElementById('<%=tbx4MCause1.ClientID%>').value = "";
            }
            else {
                document.getElementById('<%=tbx4MCause1.ClientID%>').value = document.getElementById('<%=ddCauseOptions.ClientID%>').value;
            }
        }

        function set4M_Prev() {
            if (document.getElementById('<%=ddPrevOptions.ClientID%>').value == "OTHERS") {
                document.getElementById('<%=tbx4MPrev1.ClientID%>').value = "";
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


            }
        }

        function CheckBinCat()
        {
            if (document.getElementById('<%=chkbin6.ClientID%>').checked != false || document.getElementById('<%=chkbin7.ClientID%>').checked != false || document.getElementById('<%=chkbin8.ClientID%>').checked != false || document.getElementById('<%=chkbin9.ClientID%>').checked != false || document.getElementById('<%=chkbin10.ClientID%>').checked != false || document.getElementById('<%=chkbin11.ClientID%>').checked != false || document.getElementById('<%=chkbin12.ClientID%>').checked != false || document.getElementById('<%=chkbin13.ClientID%>').checked != false || document.getElementById('<%=chkbin14.ClientID%>').checked != false || document.getElementById('<%=chkbin15.ClientID%>').checked != false || document.getElementById('<%=chkbin16.ClientID%>').checked != false || document.getElementById('<%=chkbin17.ClientID%>').checked != false || document.getElementById('<%=chkbin18.ClientID%>').checked != false || document.getElementById('<%=chkbin19.ClientID%>').checked != false || document.getElementById('<%=chkbin29.ClientID%>').checked != false || document.getElementById('<%=chkbin30.ClientID%>').checked != false || document.getElementById('<%=chkbin31.ClientID%>').checked != false)
            { 
                document.getElementById('<%=tbxreqBinCat.ClientID%>').value = "1";
            }
            else
            {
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

                document.getElementById('<%=tr_Rem.ClientID%>').style.display ='none';
                document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').style.visibility = 'visible'

                document.getElementById("tr_Con").style.display ='';
                document.getElementById('<%=ddlECondition.ClientID%>').style.visibility = 'visible'
            }
        }

        function validatePMQuality() {
            if (document.getElementById('<%=ddlQJudgement1.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement2.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement3.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement4.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement5.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement6.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement7.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement8.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement9.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement10.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement11.ClientID%>').selectedIndex != 0 && document.getElementById('<%=ddlQJudgement12.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxEDSCSP1quality.ClientID%>').selectedIndex != 0 ) {
                document.getElementById('<%=txtJudge.ClientID%>').value = "1"
            }
            else {
                document.getElementById('<%=txtJudge.ClientID%>').value = ""
            }
        }

        //document.getElementById('<=tbxQProd1.ClientID%>').selectedIndex != 0 && document.getElementById('<=tbxQProd6.ClientID%>').selectedIndex != 0 && document.getElementById('<=tbxQProd8.ClientID%>').selectedIndex != 0 && document.getElementById('<=tbxQProd10.ClientID%>').selectedIndex != 0 &&

        function validateGLQuality(valNo) {
            if (document.getElementById('<%=tbxQProd2.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd3.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd6.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd5.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd7.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd9.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd11.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxQProd12.ClientID%>').selectedIndex != 0 && document.getElementById('<%=tbxEDSCS1Pprod.ClientID%>').selectedIndex != 0) {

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
            if (valNo == "12") {
                var iniStr1 = document.getElementById('<%=tbxQProd12.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                if (nStr_space1.length < 1) {
                    document.getElementById('<%=txtProd.ClientID%>').value = "";
                    document.getElementById('<%=tbxQProd12.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtProd.ClientID%>').value = "1";
                }
            }
            if (valNo == "13") {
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

        function ChangeBT(valNo) {
            if (valNo == "1") {
                var iniStr1 = document.getElementById('<%=tbxBoxChangedfrom.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr1 = document.getElementById('<%=tbxBoxChangedTo.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                if (nStr_space1.length < 1 && nStr_space2.length < 1) {
                    document.getElementById('<%=txtQ13.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtQ13.ClientID%>').value = "1";
                }
            }
            if (valNo == "2") {
                var iniStr1 = document.getElementById('<%=tbxTesterChangeFrom.ClientID%>').value;
                var nStr_hypen1 = iniStr1.replace(/-/g, '');
                var nStr_space1 = nStr_hypen1.replace(/ /g, '');

                var iniStr1 = document.getElementById('<%=tbxTesterChangeTo.ClientID%>').value;
                var nStr_hypen2 = iniStr2.replace(/-/g, '');
                var nStr_space2 = nStr_hypen2.replace(/ /g, '');

                if (nStr_space1.length < 1 && nStr_space2.length < 1) {
                    document.getElementById('<%=txtQ14.ClientID%>').value = "";
                }
                else {
                    document.getElementById('<%=txtQ14.ClientID%>').value = "1";
                }
            }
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
            }
            else if (val == "2") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG2.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested2.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL2.ClientID%>').value = +Val1 + +Val2;
            }
            else if (val == "3") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG3.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested3.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL3.ClientID%>').value = +Val1 + +Val2;
            }
            else if (val == "4") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG4.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested4.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL4.ClientID%>').value = +Val1 + +Val2;
            }
            else if (val == "5") {
                var Val1 = document.getElementById('<%=tbxLotSampleNG5.ClientID%>').value, Val2 = document.getElementById('<%=tbxLotSampleUntested5.ClientID%>').value;
                document.getElementById('<%=tbxLotSampleTTL5.ClientID%>').value = +Val1 + +Val2;
            }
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

        function changebtnText() {
            var chbval = $('.chbE_NA:checked').val();
            console.log(chbval);
        }

        function validateEMakingUpdate() {
            if(document.getElementById('<%=tbxBMEvidence_Title.ClientID%>').value == "") {
                alert("Evidence Title field is empty, please try again.");
                return false;
            } else if (document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').value == "") {
                alert("Evidence Remarks field is empty, please try again.");
                return false;
            } else if (document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').selectedIndex  == 0) {
                alert("No selected category, please try again.");
                return false;            
            } else {
                return askConfirm('You are about to Update Evidence for this BM Request, do you want to continue?');
            }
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

    <link href="../../Content/css/select2.min.css" rel="stylesheet" />

    <script src="../../Scripts/select2.min.js"></script>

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
  
    <ajaxToolkit:Tabcontainer id="TabContainer1" runat="server" activetabindex="0" width="100%">
        
        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel1" ID="tpDetailsOfRequest" Visible="False">
            <headertemplate>DETAILS OF REQUEST</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlDetailOfReq" runat="server" defaultbutton="HiddenButton">
                    <div>
                        <table style="width: 100%">
                        <tr>
                            <td class="css-header">DETAILS OF REQUEST <asp:Button ID="HiddenButton" style="display:none;" OnClientClick="return false;" runat="server" Text="Button"></asp:Button></td>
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
                    <table style="width: 100%">
                        <tr>
                            <td colspan="2" style="vertical-align: top">
                                <asp:Panel ID="Tb1" runat="server">
                                <table class="nav-justified">
                                    <tr>
                                        <td class="auto-style1">TESTER NO:<asp:RequiredFieldValidator ID="RequiredFieldValidator7" runat="server" ControlToValidate="tbxTesterNo"  ErrorMessage="[DOR] - NoTester No" ForeColor="Red" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxTesterNo" runat="server" AutoPostBack="True" CssClass="css-input50"></asp:TextBox>
                                            
                                            <span class="auto-style20">(Please scan Tester QR Code)</span></td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">CELL LINE:<asp:RequiredFieldValidator ID="RequiredFieldValidator12" runat="server" ControlToValidate="tbxCellLine"  ErrorMessage="[DOR] - No Cell Line" ForeColor="Red" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxCellLine" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">MACHINE NO:<asp:RequiredFieldValidator ID="rfvddlMCNo" runat="server" ControlToValidate="ddlMCNo"  ErrorMessage="[DOR] - No Selected Machine" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:DropDownList ID="ddlMCNo" runat="server" AutoPostBack="True" CssClass="form-control input-sm css-combobox50"  ValidationGroup="vgFormMain" OnSelectedIndexChanged="ddlMCNo_SelectedIndexChanged1">
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">CLASSIFICATION:<asp:RequiredFieldValidator ID="rfvPMCategory" runat="server" ControlToValidate="ddlOPClassification" ErrorMessage="[DOR] - No Selected PM Category" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:DropDownList ID="ddlOPClassification" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">CONDITION:<asp:RequiredFieldValidator ID="rfvddlMCStatus" runat="server" ControlToValidate="ddlMCStatus" ErrorMessage="[DOR] - No Selected Machine Status" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td> 
                                            <asp:DropDownList ID="ddlMCStatus" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain">
                                                <asp:ListItem Value="0">Select</asp:ListItem>
                                                <asp:ListItem Value="On-Stop">On-Stop</asp:ListItem>
                                                <asp:ListItem Value="Operational">Operational</asp:ListItem>
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">TESTER TYPE:<asp:RequiredFieldValidator ID="rfvtestertype" runat="server" ControlToValidate="tbxTesterType" ErrorMessage="[DOR] - No Machine Type input" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td>
                                            <asp:TextBox ID="tbxTesterType" runat="server" CssClass="css-input50" Enabled="False"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label runat="server" ID="lblxOSTester">OS PROGRAM</asp:Label></td>
                                        <td><asp:TextBox ID="tbxOSTester" runat="server" CssClass="css-input50"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label runat="server" ID="lblFTProgram">FT PROGRAM</asp:Label><asp:RequiredFieldValidator ID="rfvFTProgram" runat="server" ControlToValidate="tbxFTProgram" ErrorMessage="[DOR] - No FTProgram input" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxFTProgram" runat="server" CssClass="css-input50" AutoPostBack="True"></asp:TextBox>
                                            <span class="auto-style20">(Please scan FTOIS)</span>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label runat="server" ID="lblWaferNo" >WAFER NO:</asp:Label><asp:RequiredFieldValidator ID="rfvWaferNo" runat="server" ControlToValidate="txtWaferNo" ErrorMessage="[DOR] - No Value Seleceted Wafer No" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="txtWaferNo" runat="server" CssClass="css-input50"></asp:TextBox></td>
                                    </tr>
                                </table>
                               </asp:Panel>
                            </td>
                            <td style="width: 4%">&nbsp;</td>
                            <td colspan="2" style="width: 48%; vertical-align: top">
                                <table class="nav-justified">
                                    <tr>
                                        <td class="auto-style1">LOT NO:<asp:RequiredFieldValidator ID="rfvLOTNo" runat="server" ControlToValidate="tbxLOTNo" ErrorMessage="[DOR] - LOT Number Field is Empty" ForeColor="Red" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxLOTNo" runat="server" AutoPostBack="True"  CssClass="css-input50" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">DEVICE NAME:<asp:RequiredFieldValidator ID="rfvDeviceName" runat="server" ControlToValidate="tbxDeviceName" ErrorMessage="[DOR] - Device Name Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxDeviceName" runat="server" CssClass="css-input50" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label runat="server" ID="lblxPKGName">PACKAGE:</asp:Label>
                                            <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                <asp:RequiredFieldValidator ID="rfvPKGName" runat="server" ErrorMessage="[DOR] - Package Name Field is Empty" ForeColor="Red" SetFocusOnError="True" ControlToValidate="tbxPKGName" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <%End If%>
                                            </td>
                                        <td>
                                            <asp:TextBox ID="tbxPKGName" runat="server" CssClass="css-input50" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">SHIPMENT DATE:<asp:RequiredFieldValidator ID="rfvShpDate" runat="server" ErrorMessage="[DOR] - Shipment Date Field is Empty" ForeColor="Red" SetFocusOnError="True" ControlToValidate="tbxShipmentDate" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> 
                                        </td>
                                        <td>

                                            <asp:TextBox ID="tbxShipmentDate" runat="server" CssClass="css-input50" TextMode="Date"></asp:TextBox>

                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">
                                            &nbsp;</td>
                                        <td>
                                            <asp:TextBox ID="tbxAcceptQRCode" runat="server" CssClass="css-input_B_50" AutoPostBack="True" ForeColor="Black"></asp:TextBox>
                                            &nbsp;<asp:Button ID="btnNoQR" runat="server" Text="No QR" OnClick="btnNoQR_Click" CausesValidation="False"/>
                                        </td>
                                    </tr> 
                                    <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                    <tr>
                                        <td class="auto-style1">
                                            <asp:Label runat="server" ID="lblxWafer">WAFER NO:</asp:Label>
                                        </td>
                                        <td>
                                            <asp:Textbox ID="tbxWafer" runat="server" CssClass="css-input_B_50"></asp:Textbox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">
                                            <asp:Label runat="server" ID="lblxIronPlate">IRON PLATE NO:</asp:Label>
                                            <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                <asp:RequiredFieldValidator ID="RequiredFieldValidator15" runat="server" ErrorMessage="[DOR] - Iron Plate Field is Empty" ForeColor="Red" SetFocusOnError="True" ControlToValidate="tbxIronPlate" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> 
                                            <%End If%>
                                        </td>
                                        <td>
                                            <asp:Textbox ID="tbxIronPlate" runat="server" CssClass="css-input_B_50"></asp:Textbox>
                                        </td>
                                    </tr>
                                     <%End If%>
                                    <tr><td colspan="2">&nbsp</td></tr>

                                    <tr><td class="css-header" colspan="2"><asp:Label runat="server" ID="lblProbeRing">PROBE RING</asp:Label></td></tr>
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td class="auto-style30"><asp:Label runat="server" ID="lblProbeRngBefore">BEFORE</asp:Label><asp:RequiredFieldValidator ID="rfvProbeRngBefore" runat="server" ControlToValidate="txtProbeRngBefore" ErrorMessage="[DOR] - No Value in Probe Ring Before" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td style="width:35%"><asp:TextBox ID="txtProbeRngBefore" runat="server" CssClass="auto-style29" Width="140px"></asp:TextBox></td>                                                    
                                                    <td class="auto-style31">&nbsp<asp:Label runat="server" ID="lblProbeRngAfter">AFTER</asp:Label><asp:RequiredFieldValidator ID="rfvProbeRngAfter" runat="server" ControlToValidate="txtProbeRngAfter" ErrorMessage="[DOR] - No Value in Probe Ring After" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td style="width:35%"> <asp:TextBox ID="txtProbeRngAfter" runat="server" CssClass="auto-style29" Width="140px"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                    <tr><td class="css-header" colspan="2"><asp:Label runat="server" ID="lblIronPlate">IRON PLATE</asp:Label></td></tr>
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td class="auto-style30"><asp:Label runat="server" ID="lblIronPlateBefore">BEFORE</asp:Label><asp:RequiredFieldValidator ID="rfvIronPlateBefore" runat="server" ControlToValidate="txtIronPlateBefore" ErrorMessage="[DOR] - No Value in Iron Plate Before" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td style="width:35%"><asp:TextBox ID="txtIronPlateBefore" runat="server" CssClass="auto-style29" Width="140px"></asp:TextBox></td>
                                                    <td class="auto-style31">&nbsp<asp:Label runat="server" ID="lblIronPlateAfter">AFTER</asp:Label> <asp:RequiredFieldValidator ID="rfvIronPlateAfter" runat="server" ControlToValidate="txtIronPlateAfter" ErrorMessage="[DOR] - No Value in Iron Plate After" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td style="width:35%"> <asp:TextBox ID="txtIronPlateAfter" runat="server" CssClass="auto-style29" Width="140px"></asp:TextBox></td>
                                                </tr>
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
                            <td style="width: 48%" class="css-header" colspan="2">STATE THE SITUATION AND PHENOMENOM IN DETAIL</td>
                            <td style="width: 4%">

                            </td>
                            <td style="width: 48%" class="css-header" colspan="2">ANDON

                            </td>
                        </tr>
                        <tr>
                            <td colspan="2" style="vertical-align:top">
                                <asp:Panel ID="Tb2" runat="server">
                                <table style="width: 100%">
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
                                        <td class="auto-style1"><asp:Label runat="server" ID="lblTestNoNg">TEST NO. NG/ OTHERS:</asp:Label><asp:RequiredFieldValidator ID="rfvddlRequestItem0" runat="server" ControlToValidate="tbxTestNoNG" ErrorMessage="[DOR] - No Test No. NG" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxTestNoNG" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">LOT NG SAMPLE DATA :<asp:RequiredFieldValidator ID="rfvddlRequestItem1" runat="server" ControlToValidate="tbxLotNG" ErrorMessage="[DOR] - No Lot Sample Data Check" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxLotNG" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label runat="server" ID="lblKSampleData">KEEP SAMPLE DATA :</asp:Label><asp:RequiredFieldValidator ID="rfvddlRequestItem2" runat="server" ControlToValidate="tbxKeepSample" ErrorMessage="[DOR] - No Keep Sample Data Check" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxKeepSample" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">BIN CATEGORY:<asp:RequiredFieldValidator ID="rfvddlRequestItem3" runat="server" ControlToValidate="tbxreqBinCat" ErrorMessage="[DOR] - No BIN Category" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbxreqBinCat" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxBinCat" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>

                                    <tr>
                                        <td></td>
                                        <td>
                                            <asp:Label ID="Label12" runat="server" CssClass="Text-Center" Text="6" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label13" runat="server" CssClass="Text-Center" Text="7" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label14" runat="server" CssClass="Text-Center" Text="8" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label25" runat="server" CssClass="Text-Center" Text="9" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label26" runat="server" CssClass="Text-Center" Text="10" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label27" runat="server" CssClass="Text-Center" Text="11" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label28" runat="server" CssClass="Text-Center" Text="12" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label29" runat="server" CssClass="Text-Center" Text="13" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label30" runat="server" CssClass="Text-Center" Text="14" Width="24px" ></asp:Label>
                                        </td>
                                    </tr>

                                    <tr>
                                        <td></td>
                                        <td>
                                            <asp:CheckBox runat = "server" ID="chkbin6" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin7" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin8" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin9" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin10" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin11" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin12" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin13" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin14" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                        </td>
                                    </tr>

                                    <tr><td>&nbsp</td></tr>

                                    <tr>
                                        <td></td>
                                        <td>
                                            <asp:Label ID="Label31" runat="server" CssClass="Text-Center" Text="15" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label32" runat="server" CssClass="Text-Center" Text="16" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label33" runat="server" CssClass="Text-Center" Text="17" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label34" runat="server" CssClass="Text-Center" Text="18" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label35" runat="server" CssClass="Text-Center" Text="19" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label36" runat="server" CssClass="Text-Center" Text="29" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label37" runat="server" CssClass="Text-Center" Text="30" Width="24px" ></asp:Label>
                                            <asp:Label ID="Label38" runat="server" CssClass="Text-Center" Text="31" Width="24px" ></asp:Label>
                                         </td>
                                    </tr>
                                    <tr>
                                        <td></td>
                                        <td>
                                            <asp:CheckBox runat = "server" ID="chkbin15" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin16" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin17" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin18" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin19" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin29" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin30" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                            <asp:CheckBox runat = "server" ID="chkbin31" CssClass="Text-Center" Width="24px" onchange="CheckBinCat();" />
                                        </td>
                                    </tr>

                                    <tr>
                                        <td></td>
                                        <td>
                                            <asp:Label ID="Label39" ForeColor="Red" runat="server" Text="(Please Select which category is NG?)" ></asp:Label>
                                        </td>
                                    </tr>  
                                    
                                    <tr>
                                        <td><asp:TextBox ID="txtReqProc" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" Width="10px"></asp:TextBox></td>
                                    </tr>

                                    <tr><td>&nbsp</td></tr>
                                    <tr><td class="auto-style1"><asp:Label runat="server" ID="lblFpCheck">FPC CHECK</asp:Label><asp:RequiredFieldValidator ID="rfvfpcheck" runat="server" ControlToValidate="ddlFPCheck" ErrorMessage="[DOR] - No Value Seleceted FPC Check" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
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
                                        <td class="auto-style1">REMARKS:<asp:RequiredFieldValidator ID="rfvddlNGDetectionCircumtances" runat="server" ControlToValidate="ddlOPRemarks" ErrorMessage="[DOR] - No Selected Remarks" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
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
                                        <td class="auto-style1">DESIGNATION:<asp:RequiredFieldValidator ID="RequiredFieldValidator6" runat="server" ControlToValidate="ddlDesignation" ErrorMessage="[DOR] - No Selected Designation" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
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
                                        <td style="vertical-align: top" class="auto-style1">MACHINE CONDITION:<asp:RequiredFieldValidator ID="rfvddlNGDetectionCircumtances0" runat="server" ControlToValidate="ddlSetup" ErrorMessage="[DOR] - No Selected Setup" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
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
                                        <td class="auto-style1">LOT CONDITION:<asp:RequiredFieldValidator ID="rfvOccurrenceFreq" runat="server" ControlToValidate="ddlOPPosition" ErrorMessage="[DOR] - No Selected Lot Position" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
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
                                                    <td class="auto-style1">TEST FLOW<asp:RequiredFieldValidator ID="rfvddlRequestItem4" runat="server" ControlToValidate="ddlTestFlow" ErrorMessage="[DOR] - No Selected Test Flow" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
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
                                        <td style="vertical-align: top" class="auto-style1">DUT CH./ Or DUT No. NG:<asp:RequiredFieldValidator ID="rfvddlRequestItem5" runat="server" ControlToValidate="txtCT13" ErrorMessage="[DOR] - No DUT CH data" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="txtCT13" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>
                                        </td>
                                        <td>
                                            <asp:Label ID="Label17" runat="server" Text="A/1" Width="40px" CssClass="Text-Center"></asp:Label>
                                            <asp:Label ID="Label18" runat="server" CssClass="Text-Center" Text="B/2" Width="34px" ></asp:Label>
                                            <asp:Label ID="Label19" runat="server" CssClass="Text-Center" Text="C/3" Width="34px" ></asp:Label>
                                            <asp:Label ID="Label20" runat="server" CssClass="Text-Center" Text="D/4" Width="34px" ></asp:Label>
                                            <asp:Label ID="Label21" runat="server" CssClass="Text-Center" Text="E/5" Width="34px" ></asp:Label>
                                            <asp:Label ID="Label22" runat="server" CssClass="Text-Center" Text="F/6" Width="34px" ></asp:Label>
                                            <asp:Label ID="Label23" runat="server" CssClass="Text-Center" Text="G/7" Width="34px" ></asp:Label>
                                            <asp:Label ID="Label24" runat="server" CssClass="Text-Center" Text="H/8" Width="34px" ></asp:Label>
                                            <asp:Label ID="Label40" runat="server" CssClass="Text-Center" Text="Greater_8Ch" Width="34px" ></asp:Label>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td></td>
                                        <td>                                            


                                            <asp:CheckBox runat = "server" ID="chkboxDUT1" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT2" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT3" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT4" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT5" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT6" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT7" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT8" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />                                            
                                            <asp:CheckBox runat = "server" ID="chkboxDUT9" CssClass="Text-Center" Width="34px" onchange="CheckDURVal();" />   
                                            <br />
                                            <asp:Label ID="Label41" ForeColor="Red" runat="server" Text="(Please select what channel/DUT are NG)" ></asp:Label>
                                            <br />
                                            <br />                          
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1" style="vertical-align: text-top">TESTBOARD/TESTBOX No. NG:<asp:RequiredFieldValidator ID="rfvddlRequestItem6" runat="server" ControlToValidate="tbxBoardBox" ErrorMessage="[DOR] - No Box No Data" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="txtCT14" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxBoardBox" MaxLength="50" runat="server" Width="250px" CssClass="css-input50"></asp:TextBox>
                                            <br />
                                            <asp:Label ID="Label42" ForeColor="Red" runat="server" Text="(Please input TESTBOARD/TESTBOX number NG?)" ></asp:Label>
                                        </td>
                                    </tr>
                                    <tr><td>&nbsp</td></tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label runat="server" ID="lblSubDutNo" >SUB-DUT NO. NG:</asp:Label><asp:RequiredFieldValidator ID="rfvddlRequestItem7" runat="server" ControlToValidate="tbxTestNoNG" ErrorMessage="[DOR] - No Test No. NG" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxSubDUT" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><%--FREQUENCY:
                                            <asp:RequiredFieldValidator ID="rfvddlRequestItem8" runat="server" ControlToValidate="tbxFreq" ErrorMessage="[DOR] - No Frequency" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--%>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxFreq" runat="server" Visible ="false" CssClass="css-input50"></asp:TextBox>
                                            <%--&nbsp;Min. Pcs.--%></td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label ID="lblGLTesterQRScan" runat="server">GL SCAN TESTER QR:</asp:Label> <%If (Me.lblBMStatusID.Text = "4" Or Me.userData_Position.Text = "GL") Then %><asp:RequiredFieldValidator ID="RFVGLTesterQRScan" runat="server" ControlToValidate="txtGLtoTEIQRValid" ErrorMessage="[DOR] -Scan tester QR Code to confirmed TE BM Done " ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %></td>
                                        <td> <asp:TextBox ID="txtGLtoTEIQRValid" runat="server" AutoPostBack="True" CssClass="css-input50"></asp:TextBox><span class="auto-style20">&nbsp;<asp:Label id="lblGLTesterQR" runat="server"> <asp:Label runat="server" ID="lblPleasescanQR">(Please scan Tester QR Code)</asp:Label></asp:Label></span> </td>                                        
                                    </tr>

                                    <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                    <tr>
                                        <td class="auto-style1">
                                            SOCKET BOARD:</td>
                                        <td>
                                            <asp:TextBox ID="tbxSocketBoard" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <%End If%>
                                    <tr>
                                                    
                                                    <td class="css-header" colspan="2"><asp:Label runat="server" ID="lblTotalQuantity">TOTAL QUANTITY ( Enter handler counter and actual visual NG)</asp:Label></td>
                                                    
                                    </tr>
                                    <tr>
                                        <td colspan="2">
                                    <table id="tblTotalQty" runat="server" class="css-tablewBorder" border="1">   
                                                <tr>
                                                    <td style="text-align: center; width: 12%">ITEM</td>
                                                    <td style="text-align: center; width: 17%">CHECKED BY</td>
                                                    <td style="text-align: center; width: 11%">PASS</td>
                                                    <td style="text-align: center; width: 11%">FAIL</td>
                                                    <td style="text-align: center; width: 11%">TTL</td>
                                                    <td style="text-align: center; width: 12%">TE VISUAL</td>
                                                    <td style="text-align: center; width: 12%">CONFIRMATION</td>
                                                    <td style="text-align: center; width: 10%"></td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center" rowspan="2">BEFORE<asp:RequiredFieldValidator ID="rfvddlRequestItem9" runat="server" ControlToValidate="tbxTTL1" ErrorMessage="[DOR] - No Total Quantity - Handler Counter and Actual Visual NG (Before)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                    </td>
                                                    <td rowspan="2">
                                                        <asp:TextBox ID="tbxCheckedBy1" runat="server" CssClass="css-input100" onkeydown="return false"></asp:TextBox></td>
                                                    <td rowspan="2">
                                                        <asp:TextBox ID="tbxPass1" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_OP();"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender20" runat="server" TargetControlID="tbxPass1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td rowspan="2">
                                                        <asp:TextBox ID="tbxFail1" runat="server" CssClass="css-input100"  onchange="ComputeTotalQty_OP();"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender21" runat="server" TargetControlID="tbxFail1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td rowspan="2">
                                                        <asp:TextBox ID="tbxTTL1" runat="server" onkeydown="return false;" CssClass="css-input100"></asp:TextBox></td>
                                                    <td rowspan="2">
                                                        <asp:TextBox ID="tbxVisual1" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxTESign" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>

                                                        TE Sign</td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="tbxPDSign1" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>

                                                        PD Sign</td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center">AFTER <% If lblBMStatusID.Text = "3" Then %> <%End If%>
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxCheckedBy2" runat="server" CssClass="css-input100" onkeydown="return false"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxPass2" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxFail2" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxTTL2" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxVisual2" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxPDSign2" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>

                                                        PD Sign</td>
                                                </tr>
                                            </table>
                                            </td>
                                        </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label ID="lblBMStatusID" runat="server" Visible="False" Text="0"></asp:Label>
                                            <asp:Label ID="lblEvidenc_AfterRef" runat="server" Text="0" Visible="False"></asp:Label>
                                        </td>
                                        <td><asp:Label ID="lblbmID" runat="server" Visible="False"></asp:Label><asp:Label ID="lblTotalStopTime" runat="server" Visible="False"></asp:Label><asp:Label ID="d" runat="server" Visible="False"></asp:Label><asp:Label ID="lblbmIDONHOLD" runat="server" Visible="False"></asp:Label><asp:Label ID="lblLastBMStop" runat="server" Visible="False"></asp:Label><asp:Label ID="lblLastBMContinue" runat="server" Visible="False"></asp:Label> <asp:TextBox ID="tbxIsHandlingBM" runat="server" Text="0" CssClass="css-nocolor"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label ID="lblSession" runat="server" Visible="False"></asp:Label></td>
                                        <td><asp:Label ID="lblTurnover" runat="server" Visible="False" />
                                        </td>
                                        <td>&nbsp;</td>
                                    </tr>

                                    <% If lblTurnover.Text = "CC" Or lblTurnover.Text = "VIS" Then %>
                                    <tr>
                                        <td style="color:red; font-weight:500"><strong>Status:</strong></td><td><strong>ONGOING PES REPAIR</strong> </td>

                                    </tr>
                                    <% End if %>

                                    <% If lblBMStatusID.Text = "30" Then %>
                                    <tr>
                                        <td style="color:red; font-weight:500">VALIDATED BY:</td><td><asp:Label runat="server" ID="lblInvalidValidatedBy" style="color:red;"></asp:Label></asp></td>

                                    </tr>
                                    <tr>
                                        <td style="color:red; font-weight:500">INVALID REQUEST REMARKS:</td><td><asp:Label runat="server" ID="lblInvalidRemarks" style="color:red;"></asp:Label></asp></td>

                                    </tr>
                                    <tr>
                                        <td style="color:red; font-weight:500">DATE/TIME:</td><td><asp:Label runat="server" ID="lblInvalidDate" style="color:red;"></asp:Label></asp></td>

                                    </tr>

                                    <tr>
                                        <asp:Label ID="lblSocketPDOnHold_Date" runat="server" Visible= "False" ></asp:Label>                                        
                                        <asp:Label ID="lblSocketPDOnHold_Release" runat="server" Visible= "False" ></asp:Label>
                                        <asp:Label ID="lblTotalSocketPDtime" runat="server" Visible= "False" ></asp:Label>
                                    </tr>

                                    <% End If %>
                                </table>
                                </asp:Panel>
                            </td>
                            <td style="vertical-align: top">
                                &nbsp;</td>
                            <td colspan="2" style="vertical-align: top">
                                <table style="width: 100%">
                                    <tr>
                                        <td class="auto-style1">Issuer<%If ((userData_Position.Text = "OP" And lblBMStatusID.Text = "0") Or (userData_Position.Text = "GL" And lblBMStatusID.Text = "0")) Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator98" runat="server" ControlToValidate="rdbAQI" ErrorMessage="[DOR] -No Selected AQI" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbAQI" runat="server" RepeatDirection="Horizontal">
                                                <asp:ListItem>YES</asp:ListItem>
                                                <asp:ListItem>NO</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>GL<%If (userData_Position.Text = "GL" And (lblBMStatusID.Text = "3" Or lblBMStatusID.Text = "0")) Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server" ControlToValidate="rdbAndon" ErrorMessage="[DOR] - No OP Andon selected" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbAndon" runat="server" RepeatDirection="Horizontal">
                                                <asp:ListItem>YES</asp:ListItem>
                                                <asp:ListItem>NO</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>Person In-Charge of Re-operation<%If userData_Position.Text = "GL" And lblBMStatusID.Text = "4" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" ControlToValidate="rdbGLAndon2" ErrorMessage="[DOR] - No Andon Re-Operation Selected" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %></td>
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
                                        <td>&nbsp;</td>
                                        <td>&nbsp;</td>
                                    </tr>
                                    <tr>
                                        <td>&nbsp;</td>
                                        <td>&nbsp;</td>
                                    </tr>
                                    <tr>
                                        <td colspan="2">&nbsp;<table>
                                                                                <% If lblBMStatusID.Text = "1" Then %>
                                    <tr><td class="auto-style25">RETURN BY:</td><td>
                                        <asp:Label ID="lblTEtoGLReturnBy" runat="server" style="color:red;"></asp:Label>&nbsp;</td></tr>
                                    <tr><td class="auto-style25">TE RETURN DATE:</td><td>
                                        <asp:Label ID="lblTEtoGLDate" runat="server" style="color:red;"></asp:Label>&nbsp;</td></tr>
                                    <tr><td class="auto-style25">TE REMARKS:</td><td>
                                        <asp:Label ID="lblReturntoPDRemarks" runat="server" style="color:red;"></asp:Label>&nbsp;</td></tr>
                                    <% End If %>
                                                              </table></td>
                                    </tr>
                                    <tr><td colspan="2">&nbsp</td></tr>
                                    <tr><td colspan="2">&nbsp</td></tr>
                                    <tr><td colspan="2">&nbsp</td></tr>
                                    <tr><td class="css-header" colspan="2"><asp:Label runat="server" ID="lblEDSTotal">EDS TOTAL</asp:Label></td></tr>  
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td class="auto-style35"><asp:Label runat="server" ID="lblDutNg">DUT NG:</asp:Label><asp:RequiredFieldValidator ID="rfvEDSDutNG" runat="server" ControlToValidate="txtEDSDutNg" ErrorMessage="[DOR] - No Value in EDS Total DUT NG" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td class="auto-style34"><asp:TextBox ID="txtEDSDutNg" runat="server" CssClass="auto-style29" Width="130px"></asp:TextBox></td>
                                                    <td class="auto-style33">&nbsp<asp:Label runat="server" ID="lblDutCount">DUT COUNT:</asp:Label><asp:RequiredFieldValidator ID="rfvEDSDUTCount" runat="server" ControlToValidate="txtEDSDutCount" ErrorMessage="[DOR] - No Value in EDS DUT Count" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator> </td>
                                                    <td style="width:35%"> <asp:TextBox ID="txtEDSDutCount" runat="server" CssClass="auto-style29" Width="130px"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                    <tr><td colspan="2">&nbsp</td></tr>
                                    <tr><td class="css-header" colspan="2"><asp:Label runat="server" ID="lblStopAdd">STOP ADDRESS</asp:Label></td></tr>
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td style="text-align:center;" class="auto-style39"><asp:Label runat="server" ID="lblStopAddX">X</asp:Label><asp:RequiredFieldValidator ID="RfvStopAddX" runat="server" ControlToValidate="txtStopAddX" ErrorMessage="[DOR] - No Value in STOP ADDRESS X" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td><asp:TextBox ID="txtStopAddX" runat="server" CssClass="auto-style29" Width="130px"></asp:TextBox></td>
                                                    <td style="text-align:center;" class="auto-style40">&nbsp<asp:Label runat="server" ID="lblStopAddY">Y</asp:Label><asp:RequiredFieldValidator ID="RfvStopAddY" runat="server" ControlToValidate="txtStopAddY" ErrorMessage="[DOR] - No Value in STOP ADDRESS Y" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td> <asp:TextBox ID="txtStopAddY" runat="server" CssClass="auto-style29" Width="130px"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>
                                    <tr><td colspan="2">&nbsp</td></tr>
                                    <tr><td class="css-header" colspan="2"><asp:Label runat="server" ID="lblStartAdd">START ADDRESS</asp:Label></td></tr>
                                    <tr>
                                        <td colspan="2">
                                            <table>
                                                <tr class="auto-style1">
                                                    <td style="text-align:center;" class="auto-style39"><asp:Label runat="server" ID="lblStartAddX">X</asp:Label> <asp:RequiredFieldValidator ID="RfvStartAddX" runat="server" ControlToValidate="txtStartAddX" ErrorMessage="[DOR] - No Value in START ADDRESS X" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td><asp:TextBox ID="txtStartAddX" runat="server" CssClass="auto-style29" Width="130px"></asp:TextBox></td>
                                                    <td style="text-align:center;" class="auto-style40">&nbsp<asp:Label runat="server" ID="lblStartAddY">Y</asp:Label> <asp:RequiredFieldValidator ID="RfvStartAddY" runat="server" ControlToValidate="txtStartAddY" ErrorMessage="[DOR] - No Value in START ADDRESS Y" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                                    <td> <asp:TextBox ID="txtStartAddY" runat="server" CssClass="auto-style29" Width="130px"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                        </td>
                                    </tr>   
                                </table>
                            </td>
                        </tr>                        
                        
                    </table>
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpOcap" Visible="False">
            <headertemplate>OCAP</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlOCap" runat="server">
                    <div>
                        <table>
                            <tr>
                                <td class="css-header">OCAP</td>
                            </tr>
                                <table>
                                    <tr>
                                        <td style="width:3%; text-align:left"><span>SET-UP QTY <%if (userData_Position.Text = "GL") Then%> <asp:RequiredFieldValidator ID="RequiredFieldValidator54" runat="server" ControlToValidate="txtWDSetupQty" ErrorMessage="[OCAP] - No OCAP Setup Quantity" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If%><br /><asp:TextBox ID="txtWDSetupQty" runat="server" CssClass="css-input50" ForeColor="Black" Width="60px"></asp:TextBox></span></td>
                                        <td style="width:3%; text-align:left"><span>WIP QTY<%if (userData_Position.Text = "GL") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator55" runat="server" ControlToValidate="txtWDWIPQty" ErrorMessage="[OCAP] - No OCAP WIP Quantity" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If%><br /><asp:TextBox ID="txtWDWIPQty" runat="server" CssClass="css-input50" ForeColor="Black" Width="60px"></asp:TextBox></span></td>
                                        <td style="width:10%; text-align:left"><span>BOX/BOARD QTY<%if (userData_Position.Text = "GL") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator56" runat="server" ControlToValidate="txtWDBoxBoardQty" ErrorMessage="[OCAP] - No OCAP Box/Board Quantity" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If%><br /><asp:TextBox ID="txtWDBoxBoardQty" runat="server" CssClass="css-input50" ForeColor="Black" Width="80px"></asp:TextBox></span></td>
                                    </tr>
                                </table>
                            <tr>
                                <td>&nbsp</td>
                            </tr>
                            <tr>
                                <td>
                                    <div style="text-align: left">
                                    <asp:Panel ID="Panel7" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center">
                                        <div style="text-align: left">
                                            <asp:GridView ID="GridView4" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" Style="margin-right: 0px" PageSize="100">
                                                <Columns>
                                                    <asp:BoundField DataField="BMOCAPName" HeaderText="CHECK ITEMS">
                                                        <HeaderStyle Wrap="False" />
                                                        <ItemStyle Wrap="True" HorizontalAlign="Left"/>
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMOCAPCheckingMethod" HeaderText="CHECKING METHOD">
                                                        <HeaderStyle Wrap="False" />
                                                        <ItemStyle Wrap="True" HorizontalAlign="Left"/>
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMOCAPTreatmentAction" HeaderText="TREATMENT / ACTION">
                                                        <HeaderStyle Wrap="False" />
                                                        <ItemStyle Wrap="True" HorizontalAlign="Left"/>
                                                    </asp:BoundField>
                                                    
                                                    <asp:TemplateField HeaderText="JUDGEMENT">
                                                        <ItemStyle wrap="False"/> 
                                                        <ItemTemplate>
                                                            <asp:DropDownList ID="ddlOCAPResult" runat="server" AutoPostBack="False" ValidationGroup="vgFormMain">
                                                                <asp:ListItem Value="0">Select</asp:ListItem>
                                                                <asp:ListItem Value="OK">OK</asp:ListItem>
                                                                <asp:ListItem Value="NG">NG</asp:ListItem>
                                                                <asp:ListItem Value="TREATED">TREATED</asp:ListItem>
                                                                <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                            </asp:DropDownList>  
                                                            <%if (userData_Position.Text = "OP") Then%><asp:RequiredFieldValidator ID="rfvOCAPResult" runat="server" ControlToValidate="ddlOCAPResult"  ErrorMessage="[OCAP] - No Selected Judgement" ForeColor="Red" InitialValue="0" SetFocusOnError="True">*</asp:RequiredFieldValidator><%End If%>
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    
                                                    <asp:TemplateField HeaderText="GL REMARKS">
                                                        <ItemStyle Wrap="False" />
                                                        <ItemTemplate>
                                                            <%-- NEED TO ADD OCAP REMARKS TO OP 7-03-2020 / NOTE: Had to extend the "Width" with the remarks 10/16/2020  --%>
                                                            <asp:TextBox ID="tbxOCAPRemarks" Width="500" runat="server" CssClass="css-input100" /><%if (userData_Position.Text = "GL") Then%><asp:RequiredFieldValidator ID="rfvOCAPResult_Rem" runat="server" ControlToValidate="tbxOCAPRemarks"  ErrorMessage="[OCAP] - No Remarks" ForeColor="Red" InitialValue="" SetFocusOnError="True">*</asp:RequiredFieldValidator><%End If%>                                                           
                                                        </ItemTemplate>                                                    
                                                    </asp:TemplateField>

                                                </Columns>
                                                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                                                <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
                                                <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
                                                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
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
            </contenttemplate>
        </ajaxToolkit:TabPanel>
        
        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel2" ID="tpDetailsofPM" Visible="False">
            <headertemplate>DETAILS OF T.E</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlDetailsofPM" runat="server">
                    <div>
                    <table style="width: 100%">
                        <tr>
                            <td class="css-header">MAINTENANCE CONTENT</td>
                        </tr>
                        <tr>
                            <td style="width: 100%">
                                <table style="width: 100%">
                                    <tr>
                                                    <td class="css-td20percent">TE RECEIVED: </td>
                                                    <td><asp:TextBox ID="tbxTEReceived" runat="server" CssClass="css-input50"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="css-td20percent"><asp:Label runat="server" ID="lblDropIC">DROP IC CHECK BEFORE WORK:</asp:Label> 
                                            <asp:RequiredFieldValidator ID="rfvPMCategory1" runat="server" ControlToValidate="tbxDropICCheck" ErrorMessage="[DETAILS OF T.E] - No Drop IC Check Before Work" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxDropICCheck" runat="server" CssClass="css-input50" onchange="DropIC();"></asp:TextBox>
                                            &nbsp;<asp:Label runat="server" ID="lblDropICpcs">pcs.</asp:Label>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; <asp:Label runat="server" ID="lblDropICifyes">IF YES, TREATED BY:</asp:Label>
                                            <asp:TextBox ID="tbxDropICTreatedBy" runat="server" CssClass="css-input10" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style11">REQUESTED TEST NO. NG<asp:RequiredFieldValidator ID="rfvPMCategory0" runat="server" ControlToValidate="tbxReqTestNoNG" ErrorMessage="[DETAILS OF T.E] - No Reuqest Test No NG" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td class="auto-style12">
                                            <asp:TextBox ID="tbxReqTestNoNG" runat="server" CssClass="css-input50"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                    <tr>
                                        <td class="auto-style11">
                                            STOP ADDRESS:
                                            <%--<asp:RequiredFieldValidator ID="RequiredFieldValidator17" runat="server" ControlToValidate="STOPX1" ErrorMessage="[DETAILS OF T.E] - Stop Address Details (X1)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator18" runat="server" ControlToValidate="STOPX2" ErrorMessage="[DETAILS OF T.E] - Stop Address Details (X2)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator19" runat="server" ControlToValidate="STOPY1" ErrorMessage="[DETAILS OF T.E] - Stop Address Details (Y1)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator20" runat="server" ControlToValidate="STOPY2" ErrorMessage="[DETAILS OF T.E] - Stop Address Details (Y2)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--%>
                                        </td>
                                        <td class="auto-style12" style="vertical-align: bottom">
                                            X= &nbsp; <asp:TextBox ID="STOPX1" runat="server" CssClass="css-input501"></asp:TextBox>&nbsp;/&nbsp;<asp:TextBox ID="STOPX2" runat="server" CssClass="css-input501"></asp:TextBox>
                                            &nbsp;&nbsp; Y= &nbsp; <asp:TextBox ID="STOPY1" runat="server" CssClass="css-input501"></asp:TextBox>&nbsp;/&nbsp;<asp:TextBox ID="STOPY2" runat="server" CssClass="css-input501"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style11">
                                            START ADDRESS:
                                            <%--<asp:RequiredFieldValidator ID="RequiredFieldValidator21" runat="server" ControlToValidate="STARTX1" ErrorMessage="[DETAILS OF T.E] - Start Address Details (X1)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator22" runat="server" ControlToValidate="STARTX2" ErrorMessage="[DETAILS OF T.E] - Start Address Details (X2)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator23" runat="server" ControlToValidate="STARTY1" ErrorMessage="[DETAILS OF T.E] - Start Address Details (Y1)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:RequiredFieldValidator ID="RequiredFieldValidator24" runat="server" ControlToValidate="STARTY2" ErrorMessage="[DETAILS OF T.E] - Start Address Details (Y2)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--%>
                                        </td>
                                        <td class="auto-style12" style="vertical-align: bottom">
                                            X= &nbsp; <asp:TextBox ID="STARTX1" runat="server" CssClass="css-input501"></asp:TextBox>&nbsp;-&nbsp;<asp:TextBox ID="STARTX2" runat="server" CssClass="css-input501"></asp:TextBox>
                                            &nbsp;&nbsp; Y= &nbsp; <asp:TextBox ID="STARTY1" runat="server" CssClass="css-input501"></asp:TextBox>&nbsp;-&nbsp;<asp:TextBox ID="STARTY2" runat="server" CssClass="css-input501"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <%End If%>
                                </table>                                                    

                            </td>
                        </tr>
                        <tr style="height: 10px">
                            <td>

                            </td>
                        </tr>
                        <tr>

                            <td class="css-header" colspan="5">ANDON</td>
                        </tr>
                        <tr>
                            <td>
                                <table style="padding: 1px; width: 30%">
                                    <tr>
                                        <td>Person In-Charge of Repair<%If userData_Position.Text = "TE" And lblBMStatusID.Text = "3" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator236" runat="server" ControlToValidate="rdbGLAndon" ErrorMessage="[DETAISL OF T.E] - No Selected Person In-Charge of Repair" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> <%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbGLAndon" runat="server" RepeatDirection="Horizontal" Enabled="False">
                                                <asp:ListItem>YES</asp:ListItem>
                                                <asp:ListItem>NO</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                </table>
                            </td>
                        </tr>
                        <tr style="height: 10px">
                            <td></td>
                        </tr>
                        <tr>
                            <td>
                                <div>
                        <table ID="tblDataHandlerCount" runat="server" class="css-tablewBorder60" border="1"> 
                                                <tr>
                                                    <td>
                                                        <table class="css-tablewBorder" border="1">
                                                            <tr><td colspan="7" class="css-header">DATA HANDLER COUNT</td></tr>
                                                <tr style="padding: 1px">
                                                    <td style="text-align: center; width: 5%">#</td>
                                                    <td style="text-align: center; width: 12%">CREATED BY</td>
                                                    <td style="text-align: center; width: 10%">PASS</td>
                                                    <td style="text-align: center; width: 10%">FAIL</td>
                                                    <td style="text-align: center; width: 10%">TOTAL</td>
                                                    <td style="text-align: center; width: 10%">VISUAL</td>
                                                    <td style="text-align: center; width: 13%">CONFIRMED BY 
                                                        <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then %> <asp:RequiredFieldValidator ID="QualityReqFLV01" runat="server" ControlToValidate="tbxE1" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 1" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>                                                       
                                                        <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD2.Text <> "") Then %> <asp:RequiredFieldValidator ID="QualityReqFLV02" runat="server" ControlToValidate="tbxE2" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 2" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>
                                                        <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD3.Text <> "") Then %> <asp:RequiredFieldValidator ID="QualityReqFLV03" runat="server" ControlToValidate="tbxE3" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 3" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>
                                                        <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD4.Text <> "") Then %> <asp:RequiredFieldValidator ID="QualityReqFLV04" runat="server" ControlToValidate="tbxE4" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 4" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>
                                                        <%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4" And tbxD5.Text <> "") Then %> <asp:RequiredFieldValidator ID="QualityReqFLV05" runat="server" ControlToValidate="tbxE5" ErrorMessage="[Details of T.E] - Total Quantity GL Confirmed is Empty 5" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>
                                                    </td>
                                                </tr>
                                                <tr style="padding: 1px">
                                                    <td style="text-align: center"> TE 1 <asp:RequiredFieldValidator ID="ReqFieldVal01" runat="server" ControlToValidate="tbxD1" ErrorMessage="[Details of T.E] - Total Quantity Field is Empty " ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                        </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxA1" runat="server" CssClass="css-input100" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxB1" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('1');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxC1" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('1');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxD1" runat="server" CssClass="css-input100" BackColor="#F9F9F9" onkeypress="return false"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxV1" runat="server" CssClass="css-input100" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxE1" runat="server" CssClass="css-input50" BackColor="#F9F9F9"></asp:TextBox>
                                                        <asp:Button ID="btnOKTE1" runat="server" Text="OK" Width="53px" CssClass="btnRoundRad" BorderColor="White" ForeColor="#666666" Enabled="False" EnableTheming="True" />
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center"> TE 2
                                                        </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxA2" runat="server" CssClass="css-input100" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxB2" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('2');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxC2" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('2');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxD2" runat="server" CssClass="css-input100" BackColor="#F9F9F9" onkeypress="return false"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxV2" runat="server" CssClass="css-input100" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxE2" runat="server" CssClass="css-input50" BackColor="#F9F9F9"></asp:TextBox>
                                                        <asp:Button ID="btnOKTE2" runat="server" Text="OK" Width="53px" CssClass="btnRoundRad" BorderColor="White" ForeColor="#666666" Enabled="False" EnableTheming="True" />
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center"> TE 3
                                                        </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxA3" runat="server" CssClass="css-input100" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxB3" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('3');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxC3" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('3');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxD3" runat="server" CssClass="css-input100" BackColor="#F9F9F9" onkeypress="return false"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxV3" runat="server" CssClass="css-input100" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxE3" runat="server" CssClass="css-input50" BackColor="#F9F9F9"></asp:TextBox>
                                                        <asp:Button ID="btnOKTE3" runat="server" Text="OK" Width="53px" CssClass="btnRoundRad" BorderColor="White" ForeColor="#666666" Enabled="False" EnableTheming="True"/>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center"> TE 4
                                                        </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxA4" runat="server" CssClass="css-input100" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxB4" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('4');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxC4" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('4');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxD4" runat="server" CssClass="css-input100" BackColor="#F9F9F9" onkeypress="return false"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxV4" runat="server" CssClass="css-input100" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxE4" runat="server" CssClass="css-input50" BackColor="#F9F9F9"></asp:TextBox>
                                                        <asp:Button ID="btnOKTE4" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="OK" Width="53px" Enabled="False" EnableTheming="True" />
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center">TE 5</td>
                                                    <td>
                                                        <asp:TextBox ID="tbxA5" runat="server" BackColor="#F9F9F9" CssClass="css-input100" onkeydown="return false"></asp:TextBox>
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxB5" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('5');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox>
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxC5" runat="server" CssClass="css-input100" onchange="ComputeTotalQty_DH('5');" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox>
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxD5" runat="server" CssClass="css-input100" BackColor="#F9F9F9" onkeypress="return false"></asp:TextBox>
                                                        <td>
                                                        <asp:TextBox ID="tbxV5" runat="server" CssClass="css-input100" BackColor="#F9F9F9" ReadOnly="True"></asp:TextBox></td>
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxE5" runat="server" BackColor="#F9F9F9" CssClass="css-input50"></asp:TextBox>
                                                        <asp:Button ID="btnOKTE5" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="OK" Width="53px" Enabled="False" EnableTheming="True" />
                                                    </td>
                                                </tr>
                                                        </table>
                                                    </td>
                                                </tr>
                                                
                        </table>
                        <br />
                        <table  id="tblTESample" runat="server" style="width: 60%">
                            <tr>
                                                    
                                                    <td class="css-header" colspan="2">TE use sample ( account all NG and Untested sample )</td>
                                                    
                                    </tr>
                                    <tr>
                                        <td colspan="2">
                                    <table class="css-tablewBorder" border="1">   
                                                <tr>
                                                    <td style="text-align: center; width: 10%">#</td>
                                                    <td style="text-align: center; width: 28%">ITEM</td>
                                                    <td style="text-align: center; width: 18%">NG</td>
                                                    <td style="text-align: center; width: 18%">UNTESTED</td>
                                                    <td style="text-align: center; width: 18%">TTL</td>
                                                    <td style="text-align: center; width: 18%">CONFIRMATION</td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center">
                                                       TE 1<asp:RequiredFieldValidator ID="RequiredFieldValidator13" runat="server" ControlToValidate="tbxLotSampleTTL1" ErrorMessage="[Details of T.E] - No Total Quantity - TE Used Quantity " ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> </td>
                                                    <td style="text-align: center" rowspan="5">LOT SAMPLE USE QTY<asp:TextBox ID="txtCT12" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleNG1" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('1');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender18" runat="server" TargetControlID="tbxLotSampleNG1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                            <td>
                                                                <asp:TextBox ID="tbxLotSampleUntested1" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('1');"></asp:TextBox>
                                                                <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender19" runat="server" TargetControlID="tbxLotSampleUntested1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                            </td>
                                                            <td>
                                                                <asp:TextBox ID="tbxLotSampleTTL1" runat="server"  onkeydown="return false;" CssClass="css-input100" BackColor="#F9F9F9"></asp:TextBox></td>
                                                            
                                                            <td>
                                                                <asp:TextBox ID="tbxLotSampleConfirmation1" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                            
                                                </tr>
                                                 <tr>
                                                    <td style="text-align: center">
                                                        TE 2</td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleNG2" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('2');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender6" runat="server" TargetControlID="tbxLotSampleNG1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleUntested2" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('2');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender7" runat="server" TargetControlID="tbxLotSampleUntested1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleTTL2" runat="server"  onkeydown="return false;" CssClass="css-input100" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleConfirmation2" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center">
                                                        TE 3</td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleNG3" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('3');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender22" runat="server" TargetControlID="tbxLotSampleNG1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleUntested3" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('3');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender23" runat="server" TargetControlID="tbxLotSampleUntested1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleTTL3" runat="server"  onkeydown="return false;" CssClass="css-input100" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleConfirmation3" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center">
                                                        TE 4</td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleNG4" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('4');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender24" runat="server" TargetControlID="tbxLotSampleNG1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleUntested4" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('4');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender25" runat="server" TargetControlID="tbxLotSampleUntested1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleTTL4" runat="server"  onkeydown="return false;" CssClass="css-input100" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleConfirmation4" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: center">
                                                        TE 5</td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleNG5" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('5');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender26" runat="server" TargetControlID="tbxLotSampleNG1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleUntested5" runat="server" CssClass="css-input100" onchange="ComputeLotSampleUse('5');"></asp:TextBox>
                                                        <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender27" runat="server" TargetControlID="tbxLotSampleUntested1" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender8" />
                                                    </td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleTTL5" runat="server"  onkeydown="return false;" CssClass="css-input100" BackColor="#F9F9F9"></asp:TextBox></td>
                                                    <td>
                                                        <asp:TextBox ID="tbxLotSampleConfirmation5" runat="server" CssClass="css-input100" ReadOnly="True" BackColor="#F9F9F9"></asp:TextBox></td>
                                                </tr>
                                            </table>
                                            </td>
                                        </tr>
                            <tr>
                                <td class="auto-style16">

                                    * Mittomonai Claim, GOOD/NG Mix countermeasure.<br /> * Use lot samples must be put on VISUAL BIN.<br /> * Both TE and PD need to countercheck declared qty.</td>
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
                                <table  class="css-tablewBorder" border="1" style="padding: 1px; width: 80%">
                                    <tr>
                                        <td class="auto-style8" colspan="3"><strong>ITEMS</strong></td>
                                        <td class="auto-style9"><strong>DATA</strong></td>
                                        <td class="auto-style9"><strong>IN-CHARGE</strong></td>
                                    </tr>
                                    <tr>
                                        <td style="height: 30px; width: 25%">

                                            LOT NG SAMPLE
                                            <asp:RequiredFieldValidator ID="rfvPMCategory15" runat="server" ControlToValidate="txtCT1" ErrorMessage="[Details of T.E] - No Lot NG Sample" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT1" runat="server" CssClass="css-nocolor" onchange="getTENo('1');" Width="5px"></asp:TextBox>
                                        </td>
                                        <td style="width: 20%" class="text-center">

                                            HI -</td>
                                        <td style="width: 20%" class="text-center">

                                            <asp:TextBox ID="tbxCI_B1" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('1');"></asp:TextBox>

                                        </td>
                                        <td style="width: 20%" class="text-center">

                                            <asp:TextBox ID="tbxCI_C1" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('1');"></asp:TextBox>
                                        </td>
                                        <td style="width: 20%" class="text-center">

                                            <asp:TextBox ID="tbxCI_D1" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="height: 30px"><asp:Label runat="server" ID="lblKeepSample">KEEP SAMPLE</asp:Label><asp:RequiredFieldValidator ID="rfvPMCategory2" runat="server" ControlToValidate="txtCT2" ErrorMessage="[Details of T.E] - No Keep Sample" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            
                                            <%-- Temporararily removed this rev 12/09/2021--%>
                                            <%-- <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                            METACERA/WAFER CHECK
                                            <%ELSE %>
                                            KEEP SAMPLE
                                            <%End If%>--%>

                                            <%--<asp:RequiredFieldValidator ID="rfvPMCategory2" runat="server" ControlToValidate="txtCT2" ErrorMessage="[Details of T.E] - No Keep Sample" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--%>
                                            <asp:TextBox ID="txtCT2" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center">LO -</td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_B2" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('2');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C2" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('2');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D2" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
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
                                        <td style="height: 30px">MACHINE ALIGNMENT ADJ<%--<asp:RequiredFieldValidator ID="RequiredFieldValidator25" runat="server" ControlToValidate="txtCT19" ErrorMessage="[Details of T.E]  - Tester Channel Change" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--%><asp:TextBox ID="txtCT19" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                            <asp:TextBox ID="tbxCI_D19" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <%End If%>
                                    <tr>
                                        <td style="height: 30px">TESTER CHANNEL CHANGE<asp:RequiredFieldValidator ID="rfvPMCategory4" runat="server" ControlToValidate="txtCT3" ErrorMessage="[Details of T.E]  - Tester Channel Change" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT3" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                            <asp:TextBox ID="tbxCI_D3" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="height: 30px">TEST BOARD/BOX CHANGE<asp:RequiredFieldValidator ID="rfvPMCategory5" runat="server" ControlToValidate="txtCT4" ErrorMessage="[Details of T.E] - No Box Change" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT4" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                            <asp:TextBox ID="tbxCI_D4" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="height: 30px">OPTION CHANGE<asp:RequiredFieldValidator ID="rfvPMCategory6" runat="server" ControlToValidate="txtCT5" ErrorMessage="[Details of T.E] - Option Change" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT5" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                            <asp:TextBox ID="tbxCI_D5" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="height: 30px">TESTER CHANGE<asp:RequiredFieldValidator ID="rfvPMCategory7" runat="server" ControlToValidate="txtCT6" ErrorMessage="[Details of T.E] - No Tester Change" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT6" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                            <asp:TextBox ID="tbxCI_D6" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="height: 30px"><asp:Label runat="server" ID="lblFinalData">FINAL DATA: KEEP SAMPLE</asp:Label><asp:RequiredFieldValidator ID="rfvPMCategory8" runat="server" ControlToValidate="txtCT7" ErrorMessage="[Details of T.E] - No Final Data Keep Sample" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <%-- Temporararily removed this rev 12/09/2021--%>
                                            <%-- <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                            WAFER GOOD
                                            <% End If %>
                                             SAMPLE--%>
                                            <%--<asp:RequiredFieldValidator ID="rfvPMCategory8" runat="server" ControlToValidate="txtCT7" ErrorMessage="[Details of T.E] - No Final Data Keep Sample" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--%>
                                            <asp:TextBox ID="txtCT7" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                        </td>
                                        <td class="text-center" colspan="2">
                                            <asp:TextBox ID="tbxCI_A7" Visible="False" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('7');"></asp:TextBox>
                                            <asp:TextBox ID="tbxCI_B7" Visible="False" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('7');"></asp:TextBox>
                                        </td>

                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C7" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('7');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D7" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style13" colspan="3">
                                             <%-- Temporararily removed this rev 12/09/2021--%>
                                            <%-- <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                            WAFER NG SAMPLE
                                            <% Else %>
                                            LOT GOOD (from untested) SAMPLE 
                                            <% End If %>--%>
                                            <span class="auto-style20"><asp:Label runat="server" ID="lblLotGood">LOT GOOD (from untested) SAMPLE</asp:Label><br /> </span> <span class="auto-style17" style="color: #CC0000">* NEVER use lot sample from GOOD tray/tube (MITTOMONAI claim)<asp:RequiredFieldValidator ID="rfvPMCategory14" runat="server" ControlToValidate="txtCT8" ErrorMessage="[Details of T.E] - No Lot Good" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <asp:TextBox ID="txtCT8" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox></span></td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_C8" runat="server" MaxLength="22" CssClass="css-combobox80" onchange="getTENo('8');"></asp:TextBox>
                                        </td>
                                        <td class="text-center">
                                            <asp:TextBox ID="tbxCI_D8" runat="server" CssClass="css-combobox80" onkeydown="return false" BackColor="#F9F9F9"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <%--<tr>
                                        <td colspan="4">
                                            </span> <span class="auto-style17" style="color: #CC0000">* NEVER use lot sample from GOOD tray/tube (MITTOMONAI claim)
                                        </td>
                                    </tr>--%>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td>

                            </td>
                        </tr>
                        <tr>
                                        <td class="css-header" colspan="5">ADJUSTMENT RECORD</td>
                                        <tr>
                                            <td>
                                                <table border="1" class="css-tablewBorder" style="width: 80%">
                                                    <tr>
                                                        <td class="auto-style10">&nbsp;</td>
                                                        <td class="text-center">&nbsp;</td>
                                                        <td class="text-center">SPECS</td>
                                                        <td class="text-center">BEFORE</td>
                                                        <td class="text-center">AFTER</td>
                                                    </tr>
                                                    <tr>
                                                        <td class="auto-style10">VR CHECK:</td>
                                                        <td class="text-center">VR1<asp:RequiredFieldValidator ID="rfvPMCategory9" runat="server" ControlToValidate="txtCT9" ErrorMessage="[Details of T.E] - Incomplete VR1" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                            <asp:TextBox ID="txtCT9" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                                        <td class="text-center">VR2<asp:RequiredFieldValidator ID="rfvPMCategory10" runat="server" ControlToValidate="txtCT10" ErrorMessage="[Details of T.E] - Incomplete VR 2" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                            <asp:TextBox ID="txtCT10" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                                        <td class="text-center">VR3<asp:RequiredFieldValidator ID="rfvPMCategory11" runat="server" ControlToValidate="txtCT11" ErrorMessage="[Details of T.E] - Incomplete VR 3" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                            <asp:TextBox ID="txtCT11" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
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
                                                        <td class="auto-style14" colspan="3">*Don’t adjust volume if no specified value in schematic diagram<br /> *If no specified value in schematic diagram, trigger ANDON.</td>
                                                        <td class="text-center">&nbsp;</td>
                                                        <td class="text-center">&nbsp;</td>
                                                    </tr>
                                                </table>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>
                                                <asp:Image ID="Image2" runat="server" ImageUrl="~/images/wafermap.JPG" /></td>
                                        </tr>
                                    </tr>
                                     <tr>
                                        <td></td>
                                    </tr>
                        
                                </table>
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel3" ID="tpTreatmentCountermeasure" Visible="False">
            <headertemplate>WORK DETAILS</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlTreatmentCMeasure" runat="server">
                        <table class="css-table">
                            <tr><td colspan="6" class="css-header">OTHER WORK DETAILS</td></tr>
                            <tr><td style="width:7%"></td>
                                
                                <td style="width:10%; text-align:center"><span>SET-UP QTY<br /><asp:TextBox ID="txtSetupQTY" ForeColor="Black"  Width="60px" runat="server" CssClass="css-input50"></asp:TextBox> </span></td>
                                <td style="width:10%; text-align:center"><span>WIP QTY<br /><asp:TextBox ID="txtWIPQTY" ForeColor="Black"  Width="60px" runat="server" CssClass="css-input50"></asp:TextBox></span></td>
                                <td style="width:13%; text-align:center"><span>BOX/BOARD QTY<br /><asp:TextBox ID="txtBOXBOARDQTY" ForeColor="Black" Width="60px" runat="server" CssClass="css-input50"></asp:TextBox></span></td>
<%--                            <td></td>
                                <td></td>
                                <td></td>--%>
                                <td style="width:6%">&nbsp;</td>
                                <td style="width:10%">ACCOUNT NO&nbsp;</td>
                                <td style="width:16%">DATE/TIME STARTED</td>
                                <td style="width:16%">DATE/TIME ENDED</td>
                                <caption>
                                    &lt;
                                </caption>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 1: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender8" runat="server" TargetControlID="tbxTreatment1" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe1" /><asp:TextBox ID="tbxWD1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('1');"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator10" runat="server" ControlToValidate="tbxWD1" ErrorMessage="[[WORK DETAILS]] - No Work Details" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc1" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <asp:TextBox ID="tbxWDate1" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDDate1" runat="server" ControlToValidate="tbx1DateStart" ErrorMessage="[Work Details] - Date Started 1 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime1" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDTime1" runat="server" ControlToValidate="tbx1TimeStart" ErrorMessage="[Work Details] - Time Started 1 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <asp:TextBox ID="tbxDate1End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDDateEnd1" runat="server" ControlToValidate="tbx1DateEnd" ErrorMessage="[Work Details] - Date Ended 1 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime1End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="rfvWDTimeEnd1" runat="server" ControlToValidate="tbx1TimeEnd" ErrorMessage="[Work Details] - Time Ended 1 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>

                                </td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 2: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender9" runat="server" TargetControlID="tbxTreatment1" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe1" /><asp:TextBox ID="tbxWD2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('2');"></asp:TextBox>
                                </td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc2" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">                               
                                    <%--<asp:TextBox ID="tbxWDate2" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate2" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator14" runat="server" ControlToValidate="tbx2DateStart" ErrorMessage="[Work Details] - Date Started 2 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime2" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator24" runat="server" ControlToValidate="tbx2TimeStart" ErrorMessage="[Work Details] - Time Started 2 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate2End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator14" runat="server" ControlToValidate="tbx2DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 2 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx2DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate2End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" ControlToValidate="tbx2DateEnd" ErrorMessage="[Work Details] - Date Ended 2 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime2End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator23" runat="server" ControlToValidate="tbx2TimeEnd" ErrorMessage="[Work Details] - Time Ended 2 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin2" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 3: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender10" runat="server" TargetControlID="tbxTreatment1" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe1" /><asp:TextBox ID="tbxWD3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('3');"></asp:TextBox>
                                </td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc3" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">                                  
                                    <%--<asp:TextBox ID="tbxWDate3" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate3" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator25" runat="server" ControlToValidate="tbx3DateStart" ErrorMessage="[Work Details] - Date Started 3 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime3" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator26" runat="server" ControlToValidate="tbx3TimeStart" ErrorMessage="[Work Details] - Time Started 3 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>                                
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate3End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator15" runat="server" ControlToValidate="tbx3DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 3 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx3DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate3End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator16" runat="server" ControlToValidate="tbx3DateEnd" ErrorMessage="[Work Details] - Date Ended 3 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime3End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator17" runat="server" ControlToValidate="tbx3TimeEnd" ErrorMessage="[Work Details] - Time Ended 3 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin3" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 4: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender11" runat="server" TargetControlID="tbxTreatment4" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe4" /> <asp:TextBox ID="tbxWD4" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('4');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc4" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <%--<asp:TextBox ID="tbxWDate4" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate4" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator18" runat="server" ControlToValidate="tbx4DateStart" ErrorMessage="[Work Details] - Date Started 4 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime4" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator29" runat="server" ControlToValidate="tbx4TimeStart" ErrorMessage="[Work Details] - Time Started 4 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>                                
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate4End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator16" runat="server" ControlToValidate="tbx4DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 4 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx4DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate4End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator19" runat="server" ControlToValidate="tbx4DateEnd" ErrorMessage="[Work Details] - Date Ended 4 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime4End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator30" runat="server" ControlToValidate="tbx4TimeEnd" ErrorMessage="[Work Details] - Time Ended 4 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>                                                                
                                </td>
<%--                                <td style="vertical-align:top">
                                    <asp:Button ID="clockin4" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 5: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender12" runat="server" TargetControlID="tbxTreatment5" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe5" /><asp:TextBox ID="tbxWD5" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('5');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc5" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <%--<asp:TextBox ID="tbxWDate5" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate5" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator31" runat="server" ControlToValidate="tbx5DateStart" ErrorMessage="[Work Details] - Date Ended 5 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime5" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator32" runat="server" ControlToValidate="tbx5TimeStart" ErrorMessage="[Work Details] - Time Ended 5 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>                                                                

                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate5End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator17" runat="server" ControlToValidate="tbx5DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 5 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx5DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate5End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator33" runat="server" ControlToValidate="tbx5DateEnd" ErrorMessage="[Work Details] - Date Ended 5 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime5End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator34" runat="server" ControlToValidate="tbx5TimeEnd" ErrorMessage="[Work Details] - Time Ended 5 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>                                                                

                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin5" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top;">Item 6: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender13" runat="server" TargetControlID="tbxTreatment6" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe6" /><asp:TextBox ID="tbxWD6" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('6');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc6" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <%--<asp:TextBox ID="tbxWDate6" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate6" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator20" runat="server" ControlToValidate="tbx6DateStart" ErrorMessage="[Work Details] - Date Ended 6 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime6" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator35" runat="server" ControlToValidate="tbx6TimeStart" ErrorMessage="[Work Details] - Time Ended 6 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate6End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator18" runat="server" ControlToValidate="tbx6DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 6 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx6DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate6End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator36" runat="server" ControlToValidate="tbx6DateEnd" ErrorMessage="[Work Details] - Date Ended 6 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime6End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator37" runat="server" ControlToValidate="tbx6TimeEnd" ErrorMessage="[Work Details] - Time Ended 6 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin6" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top" class="auto-style2">Item 7: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender14" runat="server" TargetControlID="tbxTreatment7" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe7" /><asp:TextBox ID="tbxWD7" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('7');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc7" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <%--<asp:TextBox ID="tbxWDate7" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate7" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator21" runat="server" ControlToValidate="tbx7DateStart" ErrorMessage="[Work Details] - Date Ended 7 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime7" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator38" runat="server" ControlToValidate="tbx7TimeStart" ErrorMessage="[Work Details] - Time Ended 7 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate7End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator19" runat="server" ControlToValidate="tbx7DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 7 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx7DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate7End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator39" runat="server" ControlToValidate="tbx7DateEnd" ErrorMessage="[Work Details] - Date Ended 7 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime7End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator40" runat="server" ControlToValidate="tbx7TimeEnd" ErrorMessage="[Work Details] - Time Ended 7 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin7" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 8: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender15" runat="server" TargetControlID="tbxTreatment8" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe8" /><asp:TextBox ID="tbxWD8" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('8');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc8" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <%--<asp:TextBox ID="tbxWDate8" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate8" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator22" runat="server" ControlToValidate="tbx8DateStart" ErrorMessage="[Work Details] - Date Ended 8 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime8" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator41" runat="server" ControlToValidate="tbx8TimeStart" ErrorMessage="[Work Details] - Time Ended 8 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate8End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator20" runat="server" ControlToValidate="tbx8DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 8 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx8DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate8End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator42" runat="server" ControlToValidate="tbx8DateEnd" ErrorMessage="[Work Details] - Date Ended 8 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime8End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator43" runat="server" ControlToValidate="tbx8TimeEnd" ErrorMessage="[Work Details] - Time Ended 8 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin8" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 9: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender16" runat="server" TargetControlID="tbxTreatment9" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe9" /><asp:TextBox ID="tbxWD9" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('9');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc9" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <%--<asp:TextBox ID="tbxWDate9" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate9" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator44" runat="server" ControlToValidate="tbx9DateStart" ErrorMessage="[Work Details] - Date Ended 9 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime9" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator45" runat="server" ControlToValidate="tbx9TimeStart" ErrorMessage="[Work Details] - Time Ended 9 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate9End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator21" runat="server" ControlToValidate="tbx9DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 9 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx9DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate9End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator46" runat="server" ControlToValidate="tbx9DateEnd" ErrorMessage="[Work Details] - Date Ended 9 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime9End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator47" runat="server" ControlToValidate="tbx9TimeEnd" ErrorMessage="[Work Details] - Time Ended 9 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin9" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Item 10: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="4"><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender17" runat="server" TargetControlID="tbxTreatment10" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe10" /><asp:TextBox ID="tbxWD10" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="WDVal('10');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style28">
                                    <asp:TextBox ID="tbxWAcc10" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>
                                    </td>
                                <td style="vertical-align:top">
                                    <%--<asp:TextBox ID="tbxWDate10" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxWDate10" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator48" runat="server" ControlToValidate="tbx10DateStart" ErrorMessage="[Work Details] - Date Ended 10 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime10" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator49" runat="server" ControlToValidate="tbx10TimeStart" ErrorMessage="[Work Details] - Time Ended 10 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top" class="auto-style27">
                                    <%--<asp:TextBox ID="tbxDate10End" runat="server" CssClass="css-input90" onkeydown="return false;" ValidationGroup="vgFormMain" BackColor="#F9F9F9"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator22" runat="server" ControlToValidate="tbx10DateEnd" ErrorMessage="[Work Details] - Date/Time Ended 10 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><asp:TextBox ID="tbx10DateEnd" runat="server" CssClass="css-nocolor" Width="16px"></asp:TextBox>--%>
                                    <asp:TextBox ID="tbxDate10End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Date"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator50" runat="server" ControlToValidate="tbx10DateEnd" ErrorMessage="[Work Details] - Date Ended 10 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <br />
                                    <asp:TextBox ID="tbxTime10End" runat="server" AutoPostBack="True" CssClass="css-input90" TextMode="Time"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator51" runat="server" ControlToValidate="tbx10TimeEnd" ErrorMessage="[Work Details] - Time Ended 10 is Empty Field" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
<%--                            <td style="vertical-align:top">
                                    <asp:Button ID="clockin10" runat="server" BorderColor="White" CssClass="btnRoundRad" ForeColor="#666666" Text="☼" Width="25px" Height="22px" Enabled="False" EnableTheming="True" />
                                </td>--%>
                            </tr>
                        </table>
                        <table class="css-table">
                            
                            <tr>
                                <td style="vertical-align:top">&nbsp;</td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px" colspan="6"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe10" runat="server" TargetControlID="tbxTreatment10" ValidChars=" +-" FilterType="Custom, Numbers, UppercaseLetters, LowercaseLetters" BehaviorID="_content_ftbe10" /><asp:TextBox ID="tbxTreatment10" runat="server" Columns="40" Rows="3" onchange="ActionTaken('10');" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment9" runat="server" Columns="40" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment8" runat="server" Columns="40" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment7" runat="server" Columns="40" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment6" runat="server" Columns="40" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment5" runat="server" Columns="40" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment4" runat="server" Columns="40" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment3" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment2" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbxTreatment1" runat="server" Columns="40" ValidationGroup="vgFormMain" Visible="False" Width="10px"></asp:TextBox>

                                    <asp:TextBox ID="tbx1DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx2DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx3DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx4DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx5DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx6DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx7DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx8DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx9DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx10DateStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    
                                    <asp:TextBox ID="tbx1TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx2TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx3TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx4TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx5TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx6TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx7TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx8TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx9TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx10TimeStart" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>

                                    <asp:TextBox ID="tbx1DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx2DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx3DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx4DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx5DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx6DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx7DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx8DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx9DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx10DateEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>                                    
                                    
                                    <asp:TextBox ID="tbx1TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx2TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx3TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx4TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx5TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx6TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx7TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx8TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx9TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
                                    <asp:TextBox ID="tbx10TimeEnd" runat="server" CssClass="css-nocolor" Width="10px"></asp:TextBox>
</td>

                            </tr>
                        </table>
                        <table class="css-table">
                            <tr>
                                <td style="width: 60%">

                                    Did you power off the tester before board change/board reinsertion? (Mittomonai claim)

                                    <asp:RequiredFieldValidator ID="rfvSituation1" runat="server" ControlToValidate="ddlMittomonaiClaim" ErrorMessage="[WORK DETAILS] - No Mittomonai Claim" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" InitialValue="0">*</asp:RequiredFieldValidator>

                                </td>
                                <td>

                                    <asp:DropDownList ID="ddlMittomonaiClaim" runat="server" CssClass="css-combobox40">
                                        <asp:ListItem Value="0">Select</asp:ListItem>
                                        <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                        <asp:ListItem Value="No">No</asp:ListItem>
                                        <asp:ListItem Value="Not Applicable">Not Applicable</asp:ListItem>
                                    </asp:DropDownList>

                                </td>
                            </tr>
                            <tr>
                                <td style="width: 50%" class="auto-style22">* Do not change m/c situation if burned chip and teleco abnormality happened.<br /> * Request QC analysis if any possibility of burned chip mode,except in the case of LIMIT online.</td>
                                <td>&nbsp;</td>
                            </tr>
                        </table>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel ID="tpAnalysis" runat="server" HeaderText="TabPanel1" Visible="False">
            <HeaderTemplate>ACTION TAKEN</HeaderTemplate>
            <ContentTemplate>
                <asp:Panel ID="pnlAnalysis" runat="server">
                    <div>
                        <table style="width: 100%">
                            <tr>
                            <td class="css-header">CAUSE AND VALIDATION</td>
                        </tr>
                        <tr>
                            <td style="width: 100%">
                                <table style="width: 100%">
                                    <tr>
                                        <td class="css-td20percent">WHY 1: <asp:RequiredFieldValidator ID="rfvWhy1" runat="server" ControlToValidate="tbxWhy1" ErrorMessage="[DOP] - Why 1 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxWhy1" runat="server" cssClass="css-input80" ValidationGroup="vgFormMain" MaxLength="255"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="css-td20percent">WHY 2: <asp:RequiredFieldValidator ID="rfvWhy2" runat="server" ControlToValidate="tbxWhy2" ErrorMessage="[DOP] - Why 2 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxWhy2" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain" MaxLength="255"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="css-td20percent">WHY 3:&nbsp;<asp:RequiredFieldValidator ID="rfvWhy3" runat="server" ControlToValidate="tbxWhy2" ErrorMessage="[DOP] - Why 3 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxWhy3" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain" MaxLength="255"></asp:TextBox>
                                            <asp:DropDownList ID="ddlWhy4" runat="server" AutoPostBack="True" OnSelectedIndexChanged="ddlWhy4_SelectedIndexChanged" Visible="False">
                                            </asp:DropDownList>
                                            <asp:TextBox ID="txt4M_PM" runat="server" CssClass="css-input10" MaxLength="255" ValidationGroup="vgFormMain" Visible="False"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="css-td20percent">4M:&nbsp;</td>
                                        <td>
                                            <asp:DropDownList ID="ddl4m" runat="server" onchange="Val4M();">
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
                            <td>

                            </td>
                        </tr>
                        <tr>
                            <td class="css-header">BM CAUSE ANALYSIS

                            </td>
                        </tr>
                            <tr>
                                        <td colspan="2">
                                    <table class="css-tablewBorder" border="1" style="width: 85%">   
                                                <tr>
                                                    <td style="text-align: left; width: 9%">ITEMS</td>
                                                    <td style="text-align: center; width: 18%">CAUSE</td>
                                                    <td style="text-align: center; width: 18%">PREVENTION</td>
                                                </tr>
                                                <tr>
                                                    <td></td>
                                                    <td style="text-align: center"><asp:DropDownList ID="ddCauseOptions" runat="server" Width="280px" onchange="set4M_Cause();">
                                                        </asp:DropDownList></td>
                                                    <td style="text-align: center"><asp:DropDownList ID="ddPrevOptions" runat="server" Width="280px" onchange="set4M_Prev();">
                                                        <asp:ListItem Value="0">Select</asp:ListItem>
                                                        <asp:ListItem Value="PERIODIC INSPECTION">PERIODIC INSPECTION</asp:ListItem>
                                                        <asp:ListItem Value="OFFLINE BOX REPAIR">OFFLINE BOX REPAIR</asp:ListItem>
                                                        <asp:ListItem Value="RECURRING BM COUNTERMEASSURE">RECURRING BM COUNTERMEASSURE</asp:ListItem>
                                                        <asp:ListItem Value="EDUCATION">EDUCATION</asp:ListItem>
                                                        <asp:ListItem Value="OTHERS"></asp:ListItem>
                                                        </asp:DropDownList></td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align: left"></td>
                                                    <td style="text-align: center">
                                                        <asp:TextBox ID="tbx4MCause1" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                    <td style="text-align: center">
                                                        <asp:TextBox ID="tbx4MPrev1" runat="server" CssClass="css-input100"></asp:TextBox></td>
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
                                <td><asp:TextBox ID="tbxPMUnknown" runat="server" CssClass="css-input100" ValidationGroup="vgFormMain" Columns="40" Rows="5" TextMode="MultiLine" onchange="TreatmentVal('1');"></asp:TextBox>
                                </td>
                            </tr>
                            <tr>
                                <td>

                                </td>
                            </tr>
                        <tr>
                             <td class="css-header">ACTION TAKEN<asp:RequiredFieldValidator ID="RequiredFieldValidator279" runat="server" ControlToValidate="tbxQAction" ErrorMessage="[Analysis] - No Action Taken" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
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
            <headertemplate>REPLACED PARTS</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlReplacedParts" runat="server">
                    <div>
                        <table style="width: 100%">
                        <tr>
                            <td class="css-header">CHANGED PARTS </td>
                        </tr>
                        <tr>
                            <td style="width:100%">
                                <table class="css-table">
                                    <tr>
                                        <td style="width:25%">ITEM NAME</td>
                                        <td  style="width:40%">TYPE</td>
                                        <td  style="width:15%">QTY</td>
                                        <td  style="width:5%">&nbsp;</td>
                                        <td  style="width:5%">&nbsp;</td>
                                        <td  style="width:5%">&nbsp;</td>
                                        <td  style="width:5%">&nbsp;</td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator8" runat="server" ControlToValidate="tbxChangePartsName1" ErrorMessage="[Replaced Parts] - Required Change Parts Name # 1" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxChangePartsType1" runat="server" CssClass="css-input95" ValidationGroup="vgFormMain"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator9" runat="server" ControlToValidate="tbxChangePartsType1" ErrorMessage="[Replaced Parts] - Required Change Parts Type # 1" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender1" runat="server" TargetControlID="tbxChangePartsQty1" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender1" /><asp:TextBox ID="tbxChangePartsQty1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator11" runat="server" ControlToValidate="tbxChangePartsQty1" ErrorMessage="[Replaced Parts] - Required Change Parts Qty # 1" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td>
                                            &nbsp;</td>
                                        
                                        <td>&nbsp;</td>
                                        <td>&nbsp;</td>
                                        <td>
                                            &nbsp;</td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType2" runat="server" CssClass="css-input95" ValidationGroup="vgFormMain" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender2" runat="server" TargetControlID="tbxChangePartsQty2" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender2" /><asp:TextBox ID="tbxChangePartsQty2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td>
                                            &nbsp;</td>
                                        
                                        <td>&nbsp;</td>
                                        <td>&nbsp;</td>
                                        <td>
                                            &nbsp;</td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType3" runat="server" CssClass="css-input95" ValidationGroup="vgFormMain" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender3" runat="server" TargetControlID="tbxChangePartsQty3" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender3" /><asp:TextBox ID="tbxChangePartsQty3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td>
                                            &nbsp;</td>
                                        
                                        <td>&nbsp;</td>
                                        <td>&nbsp;</td>
                                        <td>
                                            &nbsp;</td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName4" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType4" runat="server" CssClass="css-input95" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender4" runat="server" TargetControlID="tbxChangePartsQty4" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender4" /><asp:TextBox ID="tbxChangePartsQty4" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td>
                                            &nbsp;</td>
                                        
                                        <td>&nbsp;</td>
                                        <td>&nbsp;</td>
                                        <td>
                                            &nbsp;</td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName5" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType5" runat="server" CssClass="css-input95" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender5" runat="server" TargetControlID="tbxChangePartsQty5" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender5" /><asp:TextBox ID="tbxChangePartsQty5" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td>
                                            &nbsp;</td>
                                        
                                        <td>&nbsp;</td>
                                        <td>&nbsp;</td>
                                        <td>
                                            &nbsp;</td>
                                    </tr>
                                </table>
                            </td>
                        </tr>
                    </table>
                        <table>
                            <tr style="width: 50%">
                                <td>

                                    <asp:RadioButtonList ID="rblChangePartsNewReworked1" runat="server" RepeatDirection="Horizontal" style="width:100%" Width="10px" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>

                                    <asp:RadioButtonList ID="rblChangePartsNewReworked2" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsNewReworked3" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsNewReworked4" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsNewReworked5" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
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
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked1" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked2" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked3" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked4" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>
                                    <asp:RadioButtonList ID="rblChangePartsInsNewReworked5" runat="server" RepeatDirection="Horizontal" style="width:100%" Visible="False">
                                        <asp:ListItem Value="NEW">N</asp:ListItem>
                                        <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                    </asp:RadioButtonList>

                                </td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpQualityConfirmation" Visible="False">
            <headertemplate>QUALITY</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlQualityConfirmation" runat="server">
                    <div>
                         <table class="tbfont" style="width:100%">
                            <tr>
                                <td class="css-header">QUALITY CHECK</td>
                            </tr>
                             <tr>
                                 <td>
                                     <table class="css-table-01">
                                         <tr>
                                             <td class="auto-style23"><strong>CHECK ITEMS</strong> (Confirmation After BM)</td>
                                             <td class="auto-style24"><strong>PRODUCTION<%If (userData_Position.Text = "GL" And lblBMStatusID.Text = "4") Then  %><asp:RequiredFieldValidator ID="RequiredFieldValidator253" runat="server" ControlToValidate="txtProd" ErrorMessage="[Quality] - No Production" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>
                                                 </strong></td>
                                             <td class="auto-style24"><strong>JUDGEMENT<asp:RequiredFieldValidator ID="RequiredFieldValidator281" runat="server" ControlToValidate="txtJudge" ErrorMessage="[Quality] - Incomplete Judgement" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                 </strong></td>
                                         </tr>
                                         <tr>
                                             <td class="auto-style3">Is this occurred only in a certain channel in low yld investigation.
                                                 <asp:TextBox ID="txtProd" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                                 <asp:TextBox ID="txtJudge" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                                 </td>
                                             <td class="auto-style18">
                                                 <asp:DropDownList ID="tbxQProd1" runat="server" Visible="False" CssClass="css-combobox100">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="auto-style18">
                                                 <asp:DropDownList ID="ddlQJudgement1" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality();">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>
                                         <tr>
                                             <td>Confirm device name, lot slip vs. OIS?<asp:RequiredFieldValidator ID="RequiredFieldValidator238" runat="server" ControlToValidate="tbxLotSlipvsOIS" ErrorMessage="[Quality] - No Confirm device name, lot slip vs. OIS" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
&nbsp;
                                                 <asp:TextBox ID="tbxLotSlipvsOIS" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd2" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('2');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement2" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>
                                         <tr>
                                             <td>Confirm program name load vs. OIS?<asp:RequiredFieldValidator ID="RequiredFieldValidator239" runat="server" ControlToValidate="tbxLoadOIS" ErrorMessage="[Quality] - Confirm program name load vs. OIS?" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
&nbsp;<asp:TextBox ID="tbxLoadOIS" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;Test Flow?&nbsp;<asp:TextBox ID="tbxLoadTestFlow" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd3" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('3');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement3" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                                                                          
                                         </tr>
                                         <tr>
                                             <td class="auto-style19"><asp:Label ID="lblFTADisk" runat="server">FT A-Disk Used? / System Version Check</asp:Label>&nbsp;<asp:RequiredFieldValidator ID="RequiredFieldValidator241" runat="server" ControlToValidate="tbxFTADisk" ErrorMessage="[Quality] - No FT A-Disk Used? / System Version Check" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
&nbsp;<asp:TextBox ID="tbxFTADisk" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>
                                             <td class="auto-style10">
                                                 <asp:DropDownList ID="tbxQProd4" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('4');" ValidationGroup="vgFormMain" Visible="False">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="auto-style10">
                                                 <asp:DropDownList ID="ddlQJudgement4" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>                                         
                                         <tr id="Quality1EDSCSP" runat="server">
                                             <td>Need to conduct repeat accuracy check in burned chip mode n=10pcsx10times
                                                 </td>

                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd5" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('5');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement5" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>
                                         <tr id="Quality2EDSCSP" runat="server">
                                             <td>Lot Monitoring (Bunrui/ mix check) 10 pcs. min (OPERATIONAL REQUEST ONLY)&nbsp; <%If ddlMCStatus.SelectedValue = "Operational" Then %> <asp:RequiredFieldValidator ID="RequiredFieldValidator282" runat="server" ControlToValidate="ddlQJudgement14" ErrorMessage="[Quality] - Lot Monitoring is Required" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End If %>
                                                 &nbsp;</td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd6" runat="server" CssClass="css-combobox100">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement14" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>                                             
                                             <td style="border-bottom: 0 none white; border-bottom-width: thin; border-bottom-style: solid;">External Accessories Connected/Power On address set.<asp:RequiredFieldValidator ID="RequiredFieldValidator242" runat="server" ControlToValidate="tbxExternalAccessories" ErrorMessage="[Quality] - No External Accessories Connected/Power On address set" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                 &nbsp;A&nbsp;<asp:TextBox ID="tbxExternalAccessories" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;B
                                                 <asp:TextBox ID="tbxExternalAccessories_B" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>

                                             <td class="text-center" style="vertical-align: top" rowspan="2">
                                                 <asp:DropDownList ID="tbxQProd7" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('7');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center" style="vertical-align: top"  rowspan="2">
                                                 <asp:DropDownList ID="ddlQJudgement6" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>
                                         <tr>
                                             <td style="padding-left: 395px">
                                                 <asp:TextBox ID="tbxExternalAccessories0" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;&nbsp;&nbsp;&nbsp;<asp:TextBox ID="tbxExternalAccessories_B0" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <br />
                                                 <asp:TextBox ID="tbxExternalAccessories1" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;&nbsp;&nbsp;&nbsp;<asp:TextBox ID="tbxExternalAccessories_B1" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <br />
                                                 <asp:TextBox ID="tbxExternalAccessories2" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;&nbsp;&nbsp;&nbsp;<asp:TextBox ID="tbxExternalAccessories_B2" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <br />
                                                 <asp:TextBox ID="tbxExternalAccessories3" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;&nbsp;&nbsp;&nbsp;<asp:TextBox ID="tbxExternalAccessories_B3" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>
                                         </tr>
                                         <tr id="OverdriveCheck" runat="server">
                                             <td>Overdrive Check:&nbsp;&nbsp;&nbsp;&nbsp;
                                                 BEFORE:&nbsp;&nbsp;
                                                 <asp:TextBox ID="txtOverDriveBefore" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;&nbsp;&nbsp;&nbsp;
                                                 AFTER:&nbsp;&nbsp;
                                                 <asp:TextBox ID="txtOverDriveAFter" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxEDSCS1Pprod" runat="server" Visible="true" CssClass="css-combobox100">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxEDSCSP1quality" runat="server" Visible="true" CssClass="css-combobox100">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Last test no.check ( Test no.
                                                 <asp:TextBox ID="tbxLastTestNoCheck" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;)
                                                 <asp:RequiredFieldValidator ID="RequiredFieldValidator243" runat="server" ControlToValidate="tbxLastTestNoCheck" ErrorMessage="[Quality] - Last test no.check" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                 </td>

                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd8" runat="server" Visible="False" CssClass="css-combobox100">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass"></asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement7" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>
                                         <tr>
                                             <td class="auto-style12">TELEKO check with evidence(m/c print-out or picture).
                                                 </td>

                                             <td class="auto-style26">
                                                 <asp:DropDownList ID="tbxQProd9" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('9');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="auto-style26">
                                                 <asp:DropDownList ID="ddlQJudgement8" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>
                                         
                                            <% If hfLocation.Value.ToString() = "LSI3-2F" Then %>
                                         <tr>
                                             <td class="auto-style12">Overdrive check
                                                 &nbsp;
                                                 &nbsp;
                                                 Before
                                                 <%--<asp:RequiredFieldValidator ID="RequiredFieldValidator26" runat="server" ControlToValidate="tbxODBefore" ErrorMessage="[Quality] - Overdrive check (Before)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--%>
                                                 &nbsp;
                                                 <asp:TextBox ID="tbxODBefore" runat="server" CssClass="css-input20" MaxLength="25" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 &nbsp;
                                                 &nbsp;
                                                 After
                                                 <asp:RequiredFieldValidator ID="RequiredFieldValidator27" runat="server" ControlToValidate="tbxODAfter" ErrorMessage="[Quality] - Overdrive check (After)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                 &nbsp;
                                                 <asp:TextBox ID="tbxODAfter" runat="server" CssClass="css-input20" MaxLength="25" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 </td>
                                             <td class="auto-style26">
                                                 &nbsp;
                                             </td>
                                             <td class="auto-style26">
                                                 <asp:DropDownList ID="ddOverdrive" runat="server" CssClass="css-combobox100">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>
                                         <%End If%>
                                         <tr>
                                             <td>Tester Boards History Up-dated? (if boards was changed)</td>

                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd10" runat="server" Visible="False" CssClass="css-combobox100">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement9" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>                                             
                                         </tr>                                        
                                         <tr>
                                             <td>Necessity of object lot treatment</td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd11" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('11');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement10" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr id="Quality3EDSCSP" runat="server">
                                             <td>Lot samples use put on VISUAL BIN</td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd12" runat="server" CssClass="css-combobox100" onchange="validateGLQuality('12');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement11" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Tester Network Connection? (is it properly connect?)<asp:TextBox ID="txtQ11" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="tbxQProd13" runat="server" Visible="False" CssClass="css-combobox100" >
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddlQJudgement12" runat="server" CssClass="css-combobox100" onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td colspan="3"><asp:Label runat="server" ID="lblxDropICCheckAfterWork">Drop IC check after work&nbsp;</asp:Label>
                                                 <asp:TextBox ID="tbxDropICCheckAfterWork" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:Label runat="server" ID="lblxDropICCheckBy">&nbsp; pcs. If yes: treated by:</asp:Label>
                                                 <asp:TextBox ID="tbxDropICCheckBy" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                <%If (Me.txtReqProc.Text <> "EDS") Then %>
                                                    <asp:RequiredFieldValidator ID="RequiredFieldValidator244" runat="server" ControlToValidate="tbxDropICCheckAfterWork" ErrorMessage="[Quality] - Drop IC check after work" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                                <%End If%>
                                                 <asp:TextBox ID="tbxQProd14" runat="server" Enabled="False" MaxLength="255" onchange="validateGLQuality('13')" ValidationGroup="vgFormMain" Width="10px" Visible="False"></asp:TextBox>
                                                 <asp:DropDownList ID="ddlQJudgement13" runat="server" onchange="validatePMQuality();" ValidationGroup="vgFormMain" Width="30px" Visible="False">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Pass">Pass</asp:ListItem>
                                                     <asp:ListItem Value="Fail">Fail</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Lot Judgement</td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddGLJudgment" runat="server" CssClass="css-combobox100" AutoPostBack="True" OnSelectedIndexChanged="ddGLJudgment_SelectedIndexChanged" onchange="validateGLQuality('12');" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Hold">Hold</asp:ListItem>
                                                     <asp:ListItem Value="Pull-out">Pull-out</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="text-center">
                                                 <asp:DropDownList ID="ddTEJudgment" runat="server" AutoPostBack="True" CssClass="css-combobox100" OnSelectedIndexChanged="ddTEJudgment_SelectedIndexChanged"  onchange="validatePMQuality();" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Hold">Hold</asp:ListItem>
                                                     <asp:ListItem Value="Pull-out">Pull-out</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>&nbsp;</td>
                                             <td class="text-center">
                                                 <%--Had to add additional restriction for the tbxGLJudgment so that it can be monitor if ever it has no value. 6/8/2021--%>
                                                 <% If userData_Position.Text = "GL" And lblBMStatusID.Text = "4" Then %> <asp:RequiredFieldValidator ID="rfvQualityGLJudgement" runat="server" ControlToValidate="tbxGLJudgment" ErrorMessage="[Quality] - The GL Lot Judgement is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> <% End If %>
                                                 <asp:TextBox ID="tbxGLJudgment" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>
                                             <td class="text-center">
                                                 <%--Had to add additional restriction for the tbxTEJudgment so that it can be monitor if ever it has no value. 6/8/2021--%>
                                                 <% If userData_Position.Text = "TE" And lblBMStatusID.Text = "3" Then %> <asp:RequiredFieldValidator ID="rfvQualityTEJudgement" runat="server" ControlToValidate="tbxTEJudgment" ErrorMessage="[Quality] - The TE Lot Judgement is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> <% End If %>
                                                 <asp:TextBox ID="tbxTEJudgment" runat="server" CssClass="css-input20_" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                             </td>
                                         </tr>
                                     </table>
                                 </td>
                             </tr>
                             <tr>
                                 <td style="height: 10px">
                                     
                                 </td>
                             </tr>
                             <tr>
                                 <td>
                                      <table style="width: 100%" class="css-table-01">
                                         <tr>
                                             <td>

                                                 If BOX was changed from:<%If (Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP") Then %><asp:RequiredFieldValidator ID="RFVChangedBoxFrom" runat="server" ControlToValidate="tbxBoxChangedfrom" ErrorMessage="[Quality] -No Changed Box from " ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %><asp:Label ID="Label15" runat="server" CssClass="css-nocolor">0</asp:Label>
                                                 <asp:TextBox ID="tbxBoxChangedfrom" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain" onchange="ChangeBT('1');"></asp:TextBox>
                                                 &nbsp;to<%If (Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP") Then %><asp:RequiredFieldValidator ID="RFVChangedBoxTo" runat="server" ControlToValidate="tbxBoxChangedTo" ErrorMessage="[Quality] -No Changed Box to " ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>
                                                 <asp:TextBox ID="tbxBoxChangedTo" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain" onchange="ChangeBT('1');"></asp:TextBox>

                                                 <asp:TextBox ID="txtQ13" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>

                                             </td>
                                         </tr>
                                         <tr>
                                             <td>If TESTER was changed from:<%If (Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP") Then %><asp:RequiredFieldValidator ID="RFVTesterChangeFrom" runat="server" ControlToValidate="tbxTesterChangeFrom" ErrorMessage="[Quality] -No Tester Change from " ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %><asp:Label ID="Label16" runat="server" CssClass="css-nocolor">0</asp:Label>
                                                 <asp:TextBox ID="tbxTesterChangeFrom" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain" onchange="ChangeBT('2');"></asp:TextBox>
                                                 &nbsp;to<%If (Me.txtReqProc.Text = "EDS" Or Me.txtReqProc.Text = "CSP") Then %><asp:RequiredFieldValidator ID="RFVTesterChangeTo" runat="server" ControlToValidate="tbxTesterChangeTo" ErrorMessage="[Quality] -No Tester Change to " ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %>
                                                 <asp:TextBox ID="tbxTesterChangeTo" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain" onchange="ChangeBT('2');"></asp:TextBox>
                                                 <asp:TextBox ID="txtQ14" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                             </td>
                                         </tr>
                                     </table>
                                 </td>
                             </tr>
                             <tr>
                                 <td style="height: 10px">

                                 </td>
                             </tr>
                             <tr>
                                                <td><strong>QUALITY CHECK ITEMS</strong></td>
                                        </tr>
                             <tr>
                                 <td>
                                     <table style="width: 100%" class="css-table-01">
                                        
                                         <tr>
                                             <td style="width: 65%">Is Tester calibration check PASS?<asp:RequiredFieldValidator ID="RequiredFieldValidator247" runat="server" ControlToValidate="ddlQItemsYN1" ErrorMessage="[Quality] - Tester calibration check PASS" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQItemsYN1" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                        </tr>
                                         <tr>
                                             <td>Is Keep sample check PASS?&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; (n=1 pc)<asp:RequiredFieldValidator ID="RequiredFieldValidator248" runat="server" ControlToValidate="ddlQItemsYN2" ErrorMessage="[Quality] - Keep Sample Check" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQItemsYN2" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                        </tr>
                                         <tr>
                                             <td>Is NG Sample check FAIL?&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; (n=1 pc)<asp:RequiredFieldValidator ID="RequiredFieldValidator249" runat="server" ControlToValidate="ddlQItemsYN3" ErrorMessage="[Quality] - NG Sample Check" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQItemsYN3" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>

                                                 </asp:DropDownList>
                                             </td>
                                        </tr>
                                         <tr>
                                             <td>Is No IC check FAIL (1x), Test No. NG&nbsp;
                                                 <asp:TextBox ID="ddlQItemsNoIC" runat="server" CssClass="css-input20" MaxLength="255" ValidationGroup="vgFormMain"></asp:TextBox>
                                                 <asp:RequiredFieldValidator ID="RequiredFieldValidator250" runat="server" ControlToValidate="ddlQItemsNoIC" ErrorMessage="[Quality] - No IC check" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQItemsYN4" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                                 <asp:TextBox ID="txtQ18" runat="server" CssClass="css-nocolor" Width="5px"></asp:TextBox>
                                             </td>
                                        </tr>
                                         <tr>
                                             <td>Is Slot Board with PCB Cover (Super Hanyo Box)?<asp:RequiredFieldValidator ID="RequiredFieldValidator251" runat="server" ControlToValidate="ddlQItemsYN5" ErrorMessage="[Quality] - No Slot Board with PCB Cover (Super Hanyo Box)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQItemsYN5" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                        </tr>
                                         <tr>
                                             <td>Pin/Probe mark check request:
                                                 &nbsp;
                                                 Checked by:
                                                 &nbsp;
                                                 <asp:TextBox ID="txtProbeCheckBy" runat="server" CssClass="css-input20" MaxLength="255" ReadOnly="True"></asp:TextBox>
                                                 <asp:RequiredFieldValidator ID="RequiredFieldValidator28" runat="server" ControlToValidate="ddlQItemsYN5" ErrorMessage="[Quality] - No Slot Board with PCB Cover (Super Hanyo Box)" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddProbe" runat="server" CssClass="css-combobox27" ValidationGroup="vgFormMain">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                     <asp:ListItem Value="No">No</asp:ListItem>
                                                     <asp:ListItem Value="N/A">N/A</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                        </tr>
                                     </table>
                                 </td>
                             </tr>
                        </table>
                    
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat = "server" HeaderText="TabPanel6" ID="tpSummary" Visible="False">
            <headertemplate>SUMMARY</headertemplate>
            <contenttemplate>
                <asp:Panel ID = "pnlSummary" runat="server">
                    <div>
                        <table style = "width: 100%" >
                        <tr>
                            <td class="css-header">Summary</td>
                        </tr>
                                                                                 </table>
                    <br />
                    <table Class="css-table">
                        <tr>
                                             <td Class="css-td30percent">Current T.E In-Charge of Request:&nbsp;&nbsp;&nbsp; </td>
                            <td Class="css-td30percent">
                                <asp:TextBox ID = "tbxCurrentPM" runat="server" onkeydown="return false;" CssClass="css-combobox80"></asp:TextBox></td>
                            <td Class="css-td50percent">&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td> Classification:<asp:RequiredFieldValidator ID = "RequiredFieldValidator58" runat="server" ControlToValidate="ddlPMCategory" ErrorMessage="[Summary] - PM Category Field is Empty" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlPMCategory" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain">
                                </asp:DropDownList></td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td> BM Content:<asp:RequiredFieldValidator ID = "RequiredFieldValidator59" runat="server" ControlToValidate="ddlBMContentID" ErrorMessage="[SUMMARY] - No selected BM Content" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                
                            </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlBMContentID" runat="server"  CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList>
                                &nbsp;<asp:CheckBox runat = "server" ID="cbQualityIssue" Enabled="False" Visible="False" Text="Production Quality Issue"/>
                            </td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td class="auto-style19"> BM Case:</td>
                            <td class="auto-style19">
                                                         <asp:TextBox ID = "tbxBMCase" runat="server" Enabled="False" Visible="False"></asp:TextBox>
                                                         <asp:DropDownList ID="ddBMCase" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain">
                                                         </asp:DropDownList>
                            </td>
                            <td class="auto-style19"></td>
                        </tr>
                        <tr>
                                                         <td> BM Unit:<asp:RequiredFieldValidator ID = "RequiredFieldValidator60" runat="server" ControlToValidate="ddlBMUnitID" ErrorMessage="[SUMMARY] - No Selected BM Unit" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlBMUnitID" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" AutoPostBack="true"></asp:DropDownList>
                                                         <br />
                                                         </td>
                            <td></td>
                        </tr>
                        <tr>
                                                         <td> BM Point:<asp:RequiredFieldValidator ID = "RequiredFieldValidator61" runat="server" ControlToValidate="ddlBMPointID" ErrorMessage="[SUMMARY] - No Selected BM Point" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlBMPointID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList>
                                                         <br />
                                                         </td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td> Work Content:<asp:RequiredFieldValidator ID = "RequiredFieldValidator62" runat="server" ControlToValidate="ddlBMWorkContentID" ErrorMessage="[SUMMARY] - No Selected Work Content" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlBMWorkContentID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td Class="auto-style6">BM Cause:<!--<asp:RequiredFieldValidator ID = "RequiredFieldValidator63" runat="server" ControlToValidate="ddlBMCauseID" ErrorMessage="[SUMMARY] - No Selected BM Cause" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>-->
                            </td>
                            <td Class="auto-style6">
                                <asp:TextBox runat="server" ID="tbxSummaryBMWhy" CssClass="css-combobox80" Visible="False"></asp:TextBox> <asp:DropDownList ID = "ddlBMCauseID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                            <td Class="auto-style6"></td>
                        </tr>
                        <tr>
                                                                     <td> Prevention:<asp:RequiredFieldValidator ID = "RequiredFieldValidator64" runat="server" ControlToValidate="ddlPrevMeasureID" ErrorMessage="[SUMMARY] - No Selected Preventive Measure" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                                     <asp:DropDownList ID = "ddlPrevMeasureID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                            <td>&nbsp;</td>
                        </tr>
                        
                        <tr>
                                                                     <td class="auto-style19"></td>
                            <td class="auto-style19">
                                                                     <asp:RadioButtonList ID="rdbPMAndon" runat="server" RepeatDirection="Horizontal" Visible="false">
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
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat = "server" HeaderText="TabPanel5" ID="tpEvidenceMaking" Visible="False">
            <headertemplate> EVIDENCE MAKING</headertemplate>
            <contenttemplate>
                    <asp:Panel ID = "pnlEvidenceMaking" runat="server">
                    <div style = "width:100%" >
                        <table class="css-table">
                            <tr>
                                <td class="css-header">Evidence Making <% If lblEvidenc_AfterRef.Text = "1" Then %> <asp:RequiredFieldValidator ID="RequiredFieldValidator283" runat="server" ControlToValidate="BMEvidence_RCount" ErrorMessage="[EM] Incomplete Evidence Making" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain" InitialValue="0">*</asp:RequiredFieldValidator><% End If %>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table>
                                        <tr><td colspan="2"><asp:Panel ID="frmConfirmation" Visible="False" Runat="server"><asp:Label id="lblUploadResult" Runat="server"/>                                            
                                            </asp:Panel><asp:TextBox ID="BMEvidence_RCount" runat="server" CssClass="css-nocolor"></asp:TextBox></td>
                                        </tr>
                                        <tr>
                                            <td>Category: </td>
                                            <td>
                                                <asp:DropDownList ID="tbxBMEvidence_Category" runat="server" CssClass="css-input90" OnSelectedIndexChanged="tbxBMEvidence_Category_SelectedIndexChanged" AutoPostBack="True">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <%--<asp:ListItem Value="REQUEST CONTENT"></asp:ListItem>--%> <%--need to hide this content 7-27-2020--%>                                                    
                                                    <asp:ListItem Value="PHENOMENON">PHENOMENON</asp:ListItem>
                                                    <asp:ListItem Value="MACHINE COUNTER AND VISUAL BIN">MACHINE COUNTER AND VISUAL BIN</asp:ListItem>
                                                    <asp:ListItem Value="PROGRAM LOADED">PROGRAM LOADED</asp:ListItem>
                                                    <asp:ListItem Value="TEST BOARD">TEST BOARD</asp:ListItem>
                                                    <asp:ListItem Value="TEST CABLE">TEST CABLE</asp:ListItem>
                                                    <asp:ListItem Value="TELEKO EVIDENCE">TELEKO EVIDENCE</asp:ListItem>
                                                    <asp:ListItem Value="OTHER EVIDENCE">OTHER EVIDENCE</asp:ListItem>
                                                </asp:DropDownList>

                                            </td>
                                        </tr>
                                        
                                        <tr id="tr_Con" runat="server">
                                            <td runat="server">Condition:&nbsp;</td>
                                            <td runat="server">
                                                <asp:DropDownList ID="ddlECondition" runat="server" CssClass="css-input90" AutoPostBack="False">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="BEFORE">BEFORE</asp:ListItem>
                                                    <asp:ListItem Value="AFTER">AFTER</asp:ListItem>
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
                                        <tr id="tr_Rem" runat="server" >
                                            <td runat="server">Remarks: </td><td runat="server"><asp:TextBox ID="tbxBMEvidence_Desc" runat="server" CssClass="css-input90"/>
                                            <asp:TextBox ID="tbxBMEvidence_Title" runat="server" Visible="False" Width="5px"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Images: </td><td><table><tr><td><asp:fileupload ID="oFile" runat="server"/></td><td><asp:CheckBox ID="chbE_NA" runat="server" Text="N/A" onchange="changebtnText()"/></td></tr></table>
                                                <asp:HiddenField runat="server" ID="hfBMEvidence_ImgFile"/>
                                                <asp:HiddenField runat="server" ID="hfBMEvidence_UploadedBy"/>
                                                <asp:HiddenField runat="server" ID="hfBMEvidenceID"/>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">
                                                &nbsp;
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">
                                                <asp:Button runat="server" Text="Upload" id="btnUpload" onclientclick="return validateEMaking();" style="height: 26px"/>
                                                <asp:Button runat="server" Text="Update" id="btnUpdateEMaking" Enabled="False" OnClientClick="return validateEMakingUpdate();"/>
                                                <asp:Button ID="btnPreview" runat="server" Visible="False" style="height: 26px" Text="Preview" />
                                                <asp:Button ID="btnEMPrintPDF" runat="server" Text="Print to PDF" />
                                                <asp:Button ID="btnEMPrintExcell" runat="server" OnClick="btnEMPrintExcell_Click" Text="Print to Excel" />
                                            </td>
                                        </tr>
                                    </table>
                                    <br />
                                        <%-- Need to hide this content 7-27-2020 --%>
<%--                                    REQUEST CONTENT:--%>
                                            <table class="css-table">
                                                <tr>
                                                    <td>
                                                        <asp:Image ID="imgERequestContent" Width="200px" CssClass="form-control" Height="200px" runat="server" Visible="False" />
                                                    </td>
                                                </tr>
                                            </table>
                                    <br />
                                    WAFER NO:
                                            <table class="css-table">
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="tbxWaferNo" runat="server" Width="20%" CssClass="css-input20"></asp:TextBox>
                                                    </td>
                                                </tr>
                                            </table>
                                    TELEKO CHECKING
                                    <table class="css-tablewBorder" border="1" style="width: 50%">   
                                                <tr>
                                                    <td style="text-align: center; width: 43%" colspan="2">TEST CONDITION</td>
                                                    <td style="text-align: center; " colspan="2">
                                                        <asp:RadioButtonList ID="rdbDUT" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem Value="SINGLE DUT">SINGLE DUT</asp:ListItem>
                                                            <asp:ListItem>MULTI DUT</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
  
                                                </tr>
                                                <tr>
                                                    <td class="text-center">
                                                        DUT #</td>
                                                    <td class="text-center" style="width: 30%">
                                                        SAMPLE IC</td>
                                                    <td class="text-center" style="width: 30%">
                                                        RESULT</td>
                                                    <td class="text-center">
                                                        JUDGEMENT</td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="txtDUTE_1" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                    <td style="text-align: center">
                                                        <asp:DropDownList ID="txtSampleIC1" runat="server" CssClass="css-input90">
                                                            <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                            <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                            <asp:ListItem Value="NG"></asp:ListItem>
                                                            <asp:ListItem Value="NO IC"></asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxResult1" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>PASS</asp:ListItem>
                                                            <asp:ListItem>FAIL</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxJudment1" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>OK</asp:ListItem>
                                                            <asp:ListItem>NG</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                 </tr>
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="txtDUTE_2" runat="server" CssClass="css-input100"></asp:TextBox>
                                                    </td>
                                                    <td style="text-align: center">
                                                        <asp:DropDownList ID="txtSampleIC2" runat="server" CssClass="css-input90">
                                                            <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                            <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                            <asp:ListItem Value="NG"></asp:ListItem>
                                                            <asp:ListItem Value="NO IC"></asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxResult2" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>PASS</asp:ListItem>
                                                            <asp:ListItem>FAIL</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxJudment2" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>OK</asp:ListItem>
                                                            <asp:ListItem>NG</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="txtDUTE_3" runat="server" CssClass="css-input100"></asp:TextBox>
                                                    </td>
                                                    <td style="text-align: center">
                                                        <asp:DropDownList ID="txtSampleIC3" runat="server" CssClass="css-input90">
                                                            <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                            <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                            <asp:ListItem Value="NG"></asp:ListItem>
                                                            <asp:ListItem Value="NO IC"></asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxResult3" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>PASS</asp:ListItem>
                                                            <asp:ListItem>FAIL</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxJudment3" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>OK</asp:ListItem>
                                                            <asp:ListItem>NG</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="txtDUTE_4" runat="server" CssClass="css-input100"></asp:TextBox>
                                                    </td>
                                                    <td style="text-align: center">
                                                        <asp:DropDownList ID="txtSampleIC4" runat="server" CssClass="css-input90">
                                                            <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                            <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                            <asp:ListItem Value="NG"></asp:ListItem>
                                                            <asp:ListItem Value="NO IC"></asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxResult4" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>PASS</asp:ListItem>
                                                            <asp:ListItem>FAIL</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxJudment4" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>OK</asp:ListItem>
                                                            <asp:ListItem>NG</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="txtDUTE_5" runat="server" CssClass="css-input100"></asp:TextBox>
                                                    </td>
                                                    <td style="text-align: center">
                                                        <asp:DropDownList ID="txtSampleIC5" runat="server" CssClass="css-input90">
                                                            <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                            <asp:ListItem Value="GOOD">GOOD</asp:ListItem>
                                                            <asp:ListItem Value="NG"></asp:ListItem>
                                                            <asp:ListItem Value="NO IC"></asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxResult5" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>PASS</asp:ListItem>
                                                            <asp:ListItem>FAIL</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                    <td>
                                                        <asp:RadioButtonList ID="tbxJudment5" runat="server" RepeatDirection="Horizontal" Width="100%">
                                                            <asp:ListItem>OK</asp:ListItem>
                                                            <asp:ListItem>NG</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                            </table>

                                            <br />
                                            TELEKO Print-out or Manual TELEKO evidence
                                            <div style="text-align: left">
                                        <asp:Panel ID="Panel1" runat="server" ScrollBars="Horizontal" Width="30%" HorizontalAlign="Center">
                                            <div style="text-align: left">
                                              <asp:GridView ID="GridView5" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="BMEvidenceID" Style="margin-right: 0px" PageSize="30">
                                                    <Columns>
                                                     <asp:TemplateField ShowHeader="False">
                                                            <ItemTemplate>
                                                            <asp:LinkButton ID="LinkButton1" runat="server" CommandName="_Delete" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>' OnClientClick="return confirm('Are you sure you want to Delete this entry?');">DELETE </asp:LinkButton>                              
                                                        </ItemTemplate>
                                                    </asp:TemplateField>       

                                                        <%-- replace below code for an image button function to have a zoomout function rev 10/21/2020 --%>   

                                                    <%--<aspImageField DataImageUrlField="TelekoEvidence" HeaderText="Image">
                                                        <ControlStyle Height="64px" Width="64px" />
                                                        <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                        <ItemStyle HorizontalAlign="Center" Wrap="False"/>
                                                    </aspImageField>--%>

                                                    <asp:TemplateField HeaderText="IMAGE">
                                                        <ItemTemplate>
                                                            <asp:ImageButton ID="TelkoImage1" runat="server" CommandName="ZoomImage" Height="64px" BorderWidth="1px" BorderStyle="Solid" BorderColor="LightGray" Width="64px" CommandArgument='<%# Eval("TelekoEvidence") %>' ImageUrl='<%# Eval("TelekoEvidence") %>' />                                                            
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                        <%--============================================================================================--%>
                                                        
                                                        <%--for Before and After table in telko rev 10/21/2020--%>
                                                    <asp:BoundField DataField="Condition" HeaderText="CONDITION" />

                                                    </Columns>

                                                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                                                <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
                                                <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
                                                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
                                            </asp:GridView>
                                        </div>
                                    </asp:Panel>
                                    </div>
                                            <br />
                                            Ideas. Suggestions / Proposed Countermeasures:
                                            <table class="css-table">
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="tbxIdeas" runat="server" TextMode="MultiLine" Rows="5" Width="100%"></asp:TextBox>
                                                    </td>
                                                </tr>                                                 
                                                <tr>
                                                    <td>Remarks:</td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        <asp:TextBox ID="tbxRemarks" runat="server" Rows="5" TextMode="MultiLine" Width="100%"></asp:TextBox>
                                                    </td>
                                                </tr>
                                            </table>
                                    <br />
                                </td>
                            </tr>
                            <%--============================================================================================================================--%>
                            <tr><td>EVIDENCE IMAGE (BEFORE)</td></tr>  
                            <tr>
                                <td>
                                    <div style="text-align: left">
                                        <asp:Panel ID="Panel5" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center">
                                            <div style="text-align: left">
                                                <asp:GridView ID="GridView2" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="BMEvidenceID" Style="margin-right: 0px" OnRowDeleting="PendingRecordsGridview2_RowDeleting" OnRowCommand="GridView2_RowCommand" PageSize="30">
                                                    <Columns>
                                                        <asp:TemplateField ShowHeader="False">
                                                            <ItemTemplate>
                                                                <asp:LinkButton ID="LinkButton2" runat="server" CommandName="Select" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>'>EDIT </asp:LinkButton>
                                                            <asp:Label runat="server" Text=" | "></asp:Label>
                                                            <asp:LinkButton ID="LinkButton1" runat="server" CommandName="Delete" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>' OnClientClick="return confirm('Are you sure you want to Delete this entry?');">DELETE </asp:LinkButton>                              
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:BoundField DataField="BMEvidence_Title" HeaderText="TITLE" Visible="False">
                                                    <HeaderStyle Wrap="True" />
                                                    <ItemStyle Wrap="True" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMEvidence_Desc" HeaderText="REMARKS">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="True" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMEvidence_Category" HeaderText="CATEGORY">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>                                                    
                                                    <asp:BoundField DataField="Condition" HeaderText="CONDITION" />
                                                    <asp:BoundField DataField="CN" HeaderText="CN" Visible="False" />
                                                    <asp:BoundField DataField="BMEvidence_DateTime" HeaderText="DATE/TIME">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMEvidence_UploadedBy" HeaderText="UPLOADED BY">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    
                                                    <asp:TemplateField HeaderText="IMAGE">
                                                        <ItemTemplate>
                                                            <asp:ImageButton ID="Image1" runat="server" CommandName="ZoomImage" Height="64px" BorderWidth="1px" BorderStyle="Solid" BorderColor="LightGray" Width="64px" CommandArgument='<%# Eval("BMEvidence_ImgFile") %>' ImageUrl='<%# Eval("BMEvidence_ImgFile") %>' />
                                                                                                                                                                                                                        
                                                        </ItemTemplate>
                                                    </asp:TemplateField>

                                                </Columns>
                                                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                                                <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
                                                <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
                                                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
                                            </asp:GridView>
                                        </div>
                                    </asp:Panel>
                                    </div>
                                </td> 
                            </tr>
                            <%--============================================================================================================================--%>
                            
                            <tr><td>&nbsp</td></tr>

                            <%--============================================================================================================================--%>
                            <tr><td>EVIDENCE IMAGE (AFTER)</td></tr>                            
                            <tr>
                                <td>
                                    <div style="text-align: left">
                                        <asp:Panel ID="Panel2" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center">
                                            <div style="text-align: left">
                                                <asp:GridView ID="GridView6" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="BMEvidenceID" Style="margin-right: 0px" OnRowDeleting="PendingRecordsGridview6_RowDeleting" OnRowCommand="GridView6_RowCommand" PageSize="30">
                                                    <Columns>
                                                        <asp:TemplateField ShowHeader="False">
                                                            <ItemTemplate>
                                                                <asp:LinkButton ID="LinkButton2" runat="server" CommandName="Select" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>'>EDIT </asp:LinkButton>
                                                            <asp:Label runat="server" Text=" | "></asp:Label>
                                                            <asp:LinkButton ID="LinkButton1" runat="server" CommandName="Delete" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>' OnClientClick="return confirm('Are you sure you want to Delete this entry?');">DELETE </asp:LinkButton>                              
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:BoundField DataField="BMEvidence_Title" HeaderText="TITLE" Visible="False">
                                                    <HeaderStyle Wrap="True" />
                                                    <ItemStyle Wrap="True" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMEvidence_Desc" HeaderText="REMARKS">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="True" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMEvidence_Category" HeaderText="CATEGORY">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>                                                    
                                                    <asp:BoundField DataField="Condition" HeaderText="CONDITION" />
                                                    <asp:BoundField DataField="CN" HeaderText="CN" Visible="False" />
                                                    <asp:BoundField DataField="BMEvidence_DateTime" HeaderText="DATE/TIME">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMEvidence_UploadedBy" HeaderText="UPLOADED BY">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    
                                                    <asp:TemplateField HeaderText="IMAGE">
                                                        <ItemTemplate>
                                                            <asp:ImageButton ID="Image1" runat="server" CommandName="ZoomImage" Height="64px" BorderWidth="1px" BorderStyle="Solid" BorderColor="LightGray" Width="64px" CommandArgument='<%# Eval("BMEvidence_ImgFile") %>' ImageUrl='<%# Eval("BMEvidence_ImgFile") %>' />
                                                            
                                                        </ItemTemplate>
                                                    </asp:TemplateField>

                                                </Columns>
                                                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                                                <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
                                                <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
                                                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
                                            </asp:GridView>
                                        </div>
                                    </asp:Panel>
                                    </div>
                                </td> 
                            </tr>
                            <%--============================================================================================================================--%>

                            <tr>
                                <td></td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpTSC" Visible="False">
            <headertemplate>TSC</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlTSC" runat="server">
                    <div>
                        <table>
                            <tr>
                                <td class="css-header">TROUBLE SHOOTING CHECK SHEET</td>
                            </tr>
                            <tr>
                                <td>
                                    &nbsp;
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <div style="text-align: left">
                                    <asp:Panel ID="Panel6" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center">
                                        <div style="text-align: left">
                                            <asp:GridView ID="GridView3" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" Style="margin-right: 0px" PageSize="100">
                                                <Columns>
                                                    <asp:BoundField DataField="BMTscName" HeaderText="CHECK SHEET NAME" ItemStyle-HorizontalAlign="Left">
                                                        <HeaderStyle Wrap="False" />
                                                        <ItemStyle Wrap="True"/>
                                                        <ItemStyle width="20%"/>
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMTscStandard" HeaderText="STANDARD" ItemStyle-HorizontalAlign="Left">
                                                        <HeaderStyle Wrap="False" />
                                                        <ItemStyle Wrap="True"/>
                                                        <ItemStyle width="10%"/>
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMTscAdjustment" HeaderText="ADJUSTMENT" ItemStyle-HorizontalAlign="Left">
                                                        <HeaderStyle Wrap="False" />
                                                        <ItemStyle Wrap="True"/>
                                                        <ItemStyle width="10%"/>
                                                    </asp:BoundField>
                                                    <asp:TemplateField HeaderText="RESULT">
                                                        <ItemStyle width="10%"/>
                                                        <ItemTemplate>
                                                            <% if userData_Position.Text = "PM" Then %><asp:RequiredFieldValidator ID="rfvTSCResult" runat="server" ControlToValidate="rblTSCResult"  ErrorMessage="[TSC] - No Selected Result" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> <% End if %>
                                                            <asp:RadioButtonList ID="rblTSCResult" runat="server" style="width:90%" RepeatDirection="Horizontal" ValidationGroup="vgFormMain">
                                                                <asp:ListItem Value="N.G.">N.G.</asp:ListItem>
                                                                <asp:ListItem Value="O.K.">O.K.</asp:ListItem>
                                                            </asp:RadioButtonList>
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:TemplateField HeaderText="Before">
                                                        <ItemStyle width="10%"/>
                                                        <ItemTemplate>
                                                           <asp:TextBox ID="tbxTSCActualValue" runat="server" CssClass="css-input100" />
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:TemplateField HeaderText="After">
                                                        <ItemStyle width="10%"/>
                                                        <ItemTemplate>
                                                            <asp:TextBox ID="tbxTSCAfterTreatment" runat="server" CssClass="css-input100" />
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:TemplateField HeaderText="Action">
                                                        <ItemStyle width="10%"/>
                                                        <ItemTemplate>
                                                            <asp:TextBox ID="tbxTSCAction" runat="server" CssClass="css-input100"/>
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:TemplateField HeaderText="REMARKS">
                                                        <ItemStyle width="20%"/>
                                                        <ItemTemplate>
                                                            <asp:TextBox ID="tbxTSCRemarks" runat="server" CssClass="css-input100"/>
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    
                                                </Columns>
                                                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                                                <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
                                                <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
                                                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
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
            </contenttemplate>
        </ajaxToolkit:TabPanel>

       
        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpAccreditors" Visible="False">
            <headertemplate>ACCREDITORS</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlAccreditors" runat="server">
                    <div>
                        <table class="css-table">
                            <tr>
                                <td class="css-header">Maintenance Record</td>
                            </tr>
                            <tr>
                                <td>
                                    &nbsp;
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <table style="width: 100%">
                                        <tr>
                                            <td class="css-td10percent"><strong>Location:</strong></td>
                                            <td class="css-td30percent"><asp:Label ID="lblMCLocation" runat="server"></asp:Label></td>
                                            <td class="css-td10percent"><strong>Machine No:</strong></td>
                                            <td class="css-td50percent"><asp:Label ID="lblMCNo" runat="server"></asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td><strong>Request Date:</strong></td>
                                            <td><asp:Label ID="lblOccurrenceDate" runat="server"></asp:Label></td>
                                            <td><strong>Device:</strong></td>
                                            <td><asp:Label ID="lblDeviceName" runat="server"></asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td><strong>Issuer:</strong></td>
                                            <td><asp:Label ID="lblRequestedBy" runat="server"></asp:Label></td>
                                            <td><strong>Lot Number:</strong></td>
                                            <td><asp:Label ID="lblLOTNo" runat="server"></asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td><strong>Machine TYpe:</strong></td>
                                            <td><asp:Label ID="lblMCType" runat="server"></asp:Label></td>
                                            <td>&nbsp;</td>
                                            <td><asp:Label ID="lblPkgName" runat="server" Visible="False"></asp:Label></td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr><td>&nbsp;</td></tr>
                            <tr>
                                <td>
                                    <table>
                                        
                                        <tr>
                                            <td>4M Analysis:<!--<asp:RequiredFieldValidator ID="RequiredFieldValidator75" runat="server" ControlToValidate="ddlAccreditorI4MID"  ErrorMessage="[ACCREDITORS] - No Selected 4M Analysis" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--></td>
                                            <td><asp:TextBox runat="server" ID="tbxAccreditorI4MID" CssClass="css-input100" Enabled="False" Visible="False"></asp:TextBox>
                                                <asp:DropDownList ID="ddlAccreditorI4MID" runat="server"  ValidationGroup="vgFormMain">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="1">MAN</asp:ListItem>
                                                    <asp:ListItem Value="2">MACHINE</asp:ListItem>
                                                    <asp:ListItem Value="3">MATERIAL</asp:ListItem>
                                                    <asp:ListItem Value="4">METHOD</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Remarks:</td>
                                            <td>
                                                <asp:TextBox ID="tbxAccreditorRemarks" runat="server" CssClass="css-textarea100" Columns="40" Rows="5" TextMode="MultiLine" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                        </tr>
                                        <tr>
                                            <td>T.E Reply:<% if userData_Position.Text = "PM" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator77" runat="server" ControlToValidate="tbxAccreditorPMReply"  ErrorMessage="[ACCREDITORS] - PM Remarks Field is Empty" ForeColor="Red" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End if %></td>
                                            <td>
                                                <asp:TextBox ID="tbxAccreditorPMReply" runat="server" CssClass="css-textarea100" Columns="40" Rows="5" TextMode="MultiLine" Enabled="False" ValidationGroup="vgFormMain"></asp:TextBox>
                                            </td>
                                        </tr>
                                    </table>
                                </td>
                            </tr>
                            <tr>
                                <td>
                                    &nbsp;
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
                                            <td>Classfication:<asp:RequiredFieldValidator ID="RequiredFieldValidator67" runat="server" ControlToValidate="ddlAcceditorBMCategory"  ErrorMessage="[ACCREDITORS] - No Selected Category" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAcceditorBMCategory" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">

                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxAccreditorBMCategory" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>BM Content:<asp:RequiredFieldValidator ID="RequiredFieldValidator68" runat="server" ControlToValidate="ddlAccBMContentID"  ErrorMessage="[ACCREDITORS] - No Selected BM Content" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAccBMContentID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxAccBMContentID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>BM Case:<asp:RequiredFieldValidator ID="RequiredFieldValidator69" runat="server" ControlToValidate="ddlAccRequestItem"  ErrorMessage="[ACCREDITORS] - No Selected Case" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAccRequestItem" runat="server" CssClass="form-control input-sm css-input80" ValidationGroup="vgFormMain">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxAccRequestItem" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>BM Unit:<asp:RequiredFieldValidator ID="RequiredFieldValidator70" runat="server" ControlToValidate="ddlACCBMUnitID"  ErrorMessage="[ACCREDITORS] - No Selected M/C Unit" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlACCBMUnitID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain" AutoPostBack="True">
                                                    
                                                </asp:DropDownList>
                                                <br />
                                            </td>
                                            <td><asp:TextBox ID="tbxACCBMUnitID" runat="server" CssClass="css-input80" Enabled="False"/></td>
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
                                            <td>BM Point:<asp:RequiredFieldValidator ID="RequiredFieldValidator71" runat="server" ControlToValidate="ddlBMACCPointID"  ErrorMessage="[ACCREDITORS] - No Selected Position" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCPointID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                   
                                                </asp:DropDownList>
                                                <br />
                                            </td>
                                            <td><asp:TextBox ID="tbxBMACCPointID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>Work Content:<asp:RequiredFieldValidator ID="RequiredFieldValidator72" runat="server" ControlToValidate="ddlBMACCWorkContentID"  ErrorMessage="[ACCREDITORS] - No Selected Work Content" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCWorkContentID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxBMACCWorkContentID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>BM Cause:<asp:RequiredFieldValidator ID="RequiredFieldValidator73" runat="server" ControlToValidate="ddlBMACCCauseID"  ErrorMessage="[ACCREDITORS] - No Selected Cause" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCCauseID" runat="server" CssClass="css-combobox80"  ValidationGroup="vgFormMain" AutoPostBack="True" OnSelectedIndexChanged="ddlBMACCCauseID_SelectedIndexChanged">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxBMACCCauseID" runat="server" CssClass="css-input80" Enabled="False"/></td>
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
                                            <td>Preventive Meassure:<asp:RequiredFieldValidator ID="RequiredFieldValidator74" runat="server" ControlToValidate="ddlACCPrevMeasureID"  ErrorMessage="[ACCREDITORS] - No Selected Re-Occur" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlACCPrevMeasureID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxACCPrevMeasureID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>INSPN> Related BM:<asp:RequiredFieldValidator ID="RequiredFieldValidator5" runat="server" ControlToValidate="ddlAcredINSPN"  ErrorMessage="[ACCREDITORS] - No Selected INSPN Related BM" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAcredINSPN" runat="server" CssClass="css-combobox80">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxACCbmID" runat="server" CssClass="css-input80"  Enabled="False" Visible="False"/><asp:TextBox ID="tbxAcredINSPN" runat="server" CssClass="css-input80"  Enabled="False"/></td>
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
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpMachineMaintenanceHistory" Visible="False" CssClass="ajax__tab_header">
            <headertemplate>MAINTENANCE HISTORY</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlMMHistory" runat="server">
                    <div>
                        <table>
                            <tr>
                                <td>Machine Maintenance History</td>
                            </tr>
                            <tr>
                                <td>&nbsp;</td>
                            </tr>
                            <tr>
                                <td>
                                    <div style="text-align: left">
                                    <asp:Panel ID="Panel4" runat="server" Width="100%" HorizontalAlign="Center">
                                        <div style="text-align: left; overflow-x: auto; width: 1250px">
                                            <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="bmID" Style="margin-right: 0px" OnPageIndexChanging="GridView1_PageIndexChanging">
                                                <Columns>
                                                    <asp:BoundField DataField="PMCategory" HeaderText="PM CATEGORY">
                                                    <HeaderStyle Wrap="False" />
                                                    <ItemStyle Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="SubProcess" HeaderText="SUBPROCESS">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="MCNo" HeaderText="MC No.">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="MCType" HeaderText="MCType">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="LOTNo" HeaderText="LOT NO.">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="DeviceName" HeaderText="DEVICE NAME">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="RequestItem" HeaderText="REQUEST ITEM">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="True" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="RequestedBy" HeaderText="REQUESTED BY">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="TimeOfRequest" HeaderText="DATE/TIME">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="True" />
                                                    </asp:BoundField>
                
                                                    <asp:BoundField DataField="Why1" HeaderText="WHY 1" />
                                                    <asp:BoundField DataField="Why2" HeaderText="WHY 2" />
                                                    <asp:BoundField DataField="Why3" HeaderText="WHY 3" />
                                                    <asp:BoundField DataField="BMWhy" HeaderText="WHY 4" />
                                                    <asp:BoundField DataField="Treatment1" HeaderText="Treatment 1" />
                                                    <asp:BoundField DataField="Treatment2" HeaderText="Treatment 2" />
                                                    <asp:BoundField DataField="Treatment3" HeaderText="Treatment 3" />
                                                    <asp:BoundField DataField="Treatment4" HeaderText="Treatment 4" />
                                                    <asp:BoundField DataField="Treatment5" HeaderText="Treatment 5" />
                                                    <asp:BoundField DataField="Treatment6" HeaderText="Treatment 6" />
                                                    <asp:BoundField DataField="Treatment7" HeaderText="Treatment 7" />
                                                    <asp:BoundField DataField="Treatment8" HeaderText="Treatment 8" />
                                                    <asp:BoundField DataField="Treatment9" HeaderText="Treatment 9" />
                                                    <asp:BoundField DataField="Treatment10" HeaderText="Treatment 10" />
                                                    <asp:BoundField DataField="Treatment12" HeaderText="Treatment 11" />
                                                    <asp:BoundField DataField="Treatment12" HeaderText="Treatment 12" />
                                                    <asp:BoundField DataField="Treatment13" HeaderText="Treatment 13" />
                                                    <asp:BoundField DataField="Treatment14" HeaderText="Treatment 14" />
                
                                                </Columns>
                                                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                                                <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
                                                <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
                                                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
                                            </asp:GridView>
                                        </div>
                                    </asp:Panel>
                                </div>
                                </td> 
                            </tr>
                            <tr>
                                <td>&nbsp;</td>
                            </tr>
                            
                            <tr>
                                <td>
                                    <asp:Button ID="btnExportMHExcel" runat="server" CssClass="roundCorner" Text="Export to Excel" Width="132px" />
                                </td>
                            </tr>
                            <tr><td>&nbsp;</td></tr>
                        </table>

                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>
        

    </ajaxToolkit:Tabcontainer>
    
    
    
    <ajaxToolkit:ModalPopupExtender ID="mpeGLInvalidOPReq" runat="server" TargetControlId="btnGLInvalidOPReq" PopupControlID="ModalPanel_GLInvalidOPReeq" OkControlID="lblGLInvalidReason" CancelControlID="btnDummyClose" X="450" Y="200" dropshadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_GLInvalidOPReeq" runat="server">
        <div style="width:400px;height:200px;padding: 2px 2px 2px 2px; background-color:lightgray">
            <table style="width:100%">
                <tr>
                    <td style="height:35px; background-color:black; padding: 1px 7px 1px 4px">
                        <span class="glyphicon glyphicon-question-sign" style="color:white"></span>&nbsp;<strong style="color: white">INVALID REQUEST</strong>
                    </td>
                </tr>                
                <tr><td>&nbsp;</td></tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="vertical-align:middle; padding: 1px 7px 1px 4px">
                        <asp:Label runat="server" ID="lblGLInvalidReason" Text="Reason: "></asp:Label>
                        <%--<asp:RequiredFieldValidator ID="RequiredFieldValidator78" runat="server" ControlToValidate="tbxGLInvalidReason" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalGLtoPM">*</asp:RequiredFieldValidator>--%>
                        <asp:TextBox ID="tbxGLInvalidReason" runat="server" CssClass="tbxform" Width="250px" ValidationGroup="vgModalGLtoPM"></asp:TextBox>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="text-align:center">
                        <asp:Button ID="btnGLInvalidOPReqOK" runat="server" Text="CONFIRM" onclientclick="return DoValidateForm('vgModalGLtoPM');" Width="100px" Height="40px"/>
                        <asp:Button ID="btnDummyClose" runat="server" Text="CANCEL" Width="100px" Height="40px"/>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
            </table>
        </div>
       
    </asp:Panel>
      
    <ajaxToolkit:ModalPopupExtender ID="mpePMApproveGLOPReq" runat="server" TargetControlId="cbtnPMApproveGLOPReq_Invalid" PopupControlID="ModalPanel_cbtnPMApproveGLOPReq_Invalid" OkControlID="OKButton_cbtnPMApproveGLOPReq_Invalid" X="450" Y="200" dropshadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_cbtnPMApproveGLOPReq_Invalid" runat="server">
        <div style="width:400px;height:200px;padding: 2px 2px 2px 2px; background-color:lightgray">
            <table style="width:100%">
                <tr>
                    <td style="height:35px; background-color:black; padding: 1px 7px 1px 4px">
                        <span class="glyphicon glyphicon-question-sign" style="color:white"></span>&nbsp;<strong style="color: white">INVALID REQUEST</strong><br>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="vertical-align:middle; padding: 1px 7px 1px 4px">
                        <asp:Label runat="server" ID="Label1" Text="Reason: "></asp:Label><asp:RequiredFieldValidator ID="RequiredFieldValidator79" runat="server" ControlToValidate="tbPMInvalidReason" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalPMtoGLOP">*</asp:RequiredFieldValidator>
                        <asp:TextBox ID="tbPMInvalidReason" runat="server" CssClass="tbxform" Width="250px" ValidationGroup="vgModalPMtoGLOP"></asp:TextBox>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="text-align:center">
                        <asp:Button ID="btnConfirmStartPM_Invalid" runat="server" CssClass="roundCorner" Text="Confirm" onclientclick="return DoValidateForm('vgModalPMtoGLOP');" Width="100px" Height="40px" />                        
                        <asp:Button ID="OKButton_cbtnPMApproveGLOPReq_Invalid" runat="server" Text="Close" Width="100px" Height="40px"/>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
            </table>
        </div>
       
    </asp:Panel>

    <ajaxToolkit:ModalPopupExtender ID="mpePEApprovePMTurnover" runat="server" TargetControlId="cbtnPEApprovePMTurnover" PopupControlID="ModalPanel_cbtnPEApprovePMTurnover" OkControlID="OKButton_cbtnPEApprovePMTurnover"  X="450" Y="200" dropshadow="true" BackgroundCssClass="modalBackground"/>
    <asp:Panel ID="ModalPanel_cbtnPEApprovePMTurnover" runat="server" >
        <div style="width:500px;height:200px;padding: 2px 2px 2px 2px; background-color:lightgray">
            <table style="width:100%">
                <tr>
                    <td style="height:35px; background-color:black; padding: 1px 7px 1px 4px">
                        <span class="glyphicon glyphicon-question-sign" style="color:white"></span>&nbsp;<strong style="color: white">CONFIRM REQUEST</strong><br>

                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="vertical-align:middle; padding: 1px 7px 1px 4px">
                        <asp:RadioButtonList ID="rblisValidRequest" runat="server" AutoPostBack="True" RepeatDirection="Horizontal" >
                            <asp:ListItem Selected="True" Value="Valid">Valid Request</asp:ListItem>
                            <asp:ListItem Value="Invalid">Invalid Request</asp:ListItem>
                        </asp:RadioButtonList>             
                    </td>
                </tr>
                <tr>
                    <td  style="vertical-align:middle; padding: 1px 7px 1px 4px">
                        <asp:Label runat="server" ID="Label2" Text="Reason: "></asp:Label><%if (rblisValidRequest.SelectedValue = "Invalid") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator80" runat="server" ControlToValidate="tbxPEConfirmPMTurnoverReason" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalPETurnoverPM">*</asp:RequiredFieldValidator><% end If %>
                        <asp:TextBox ID="tbxPEConfirmPMTurnoverReason" runat="server" CssClass="tbxform" Width="250px" Enabled="False" ValidationGroup="vgModalPETurnoverPM"></asp:TextBox>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="text-align:center">
                        <asp:Button ID="btnPEConfirmPMTurnover" runat="server" CssClass="roundCorner" Text="Confirm" onclientclick="return DoValidateForm('vgModalPETurnoverPM');" Width="100px" Height="40px" ValidationGroup="vgModalPETurnoverPM"/>
                        <asp:Button ID="Button2" runat="server" CssClass="roundCorner" Text="Void" onclientclick="return DoValidateForm('vgModalPETurnoverPM');" Width="100px" Height="40px" ValidationGroup="vgModalPETurnoverPM" Visible="False"/>
                        <asp:Button ID="btnPETurnoverToPM" runat="server" CssClass="roundCorner" Text="Turnover to PM" onclientclick="return askConfirm('You are about to turnover this request, do you want to continue?')" Width="130px" Height="40px"/>
                        <asp:Button ID="OKButton_cbtnPEApprovePMTurnover" runat="server" Text="Close" Width="100px" Height="40px"/>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
            </table>
        </div>
       
    </asp:Panel>
    
    <ajaxToolkit:ModalPopupExtender ID="mpePMConfirmPEDone" runat="server" TargetControlId="cbtnPMConfirmPEDone" PopupControlID="ModalPanel_cbtnPMConfirmPEDone" OkControlID="OKButton_cbtnPMConfirmPEDone" X="500" Y="300" />
    <asp:Panel ID="ModalPanel_cbtnPMConfirmPEDone" runat="server" Width="2500px">ValidationGroup
        <div>
            <table style="background-color:lightgray">
                <tr><td style="height:30px; background-color:skyblue"><strong>Confirm Request</strong><br></td></tr>
                <tr>
                    <td>
                        <asp:RadioButtonList ID="RadioButtonList18" runat="server" AutoPostBack="True" RepeatDirection="Horizontal">
                            <asp:ListItem Selected="True">Valid Request</asp:ListItem>
                            <asp:ListItem>Invalid Request</asp:ListItem>
                        </asp:RadioButtonList>             
                    </td>
                </tr>
                <tr>
                    <td style="vertical-align:middle">
                        <asp:Label runat="server" ID="Label3" Text="Reason: "></asp:Label>
                        <asp:TextBox ID="TextBox61" runat="server" CssClass="tbxform" Width="250px"></asp:TextBox>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td>
                        <asp:Button ID="btnPMConfirmPEDone" runat="server" CssClass="roundCorner" Text="Confirm" onclientclick="return askConfirm('You are about to confirm this request, do you want to continue?')"/>
                        <asp:Button ID="Button3" runat="server" CssClass="roundCorner" Text="Void" onclientclick="return askConfirm('You are about to void this request, do you want to continue?')" Visible="False"/>
                        <asp:Button ID="btnPMReturnToPE" runat="server" CssClass="roundCorner" Text="Return to PE" onclientclick="return askConfirm('You are about to return this request, do you want to continue?')"/>
                        <asp:Button ID="OKButton_cbtnPMConfirmPEDone" runat="server" Text="Close"/>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
            </table>
        </div>
       
    </asp:Panel>

    <ajaxToolkit:ModalPopupExtender ID="mpeGLResolvedOPReq" runat="server" TargetControlId="cbtnGLResolvedOPReq" PopupControlID="ModalPanel_GLResolved" OkControlID="btnCloseGLRes" X="450" Y="200" dropshadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_GLResolved" runat="server">
        <div style="width:400px;height:250px;padding: 2px 2px 2px 2px; background-color:lightgray">
            <table style="width:100%">
                <tr>
                    <td style="height:35px; background-color:black; padding: 1px 7px 1px 4px">
                        <span class="glyphicon glyphicon-question-sign" style="color:white"></span>&nbsp;<strong style="color: white">OCAP RESOLVED</strong><br>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="vertical-align: top; padding: 1px 7px 1px 4px">
                        GL Comment: 
                        <%--<asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" ControlToValidate="tbxGLComment" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgGLResolved">*</asp:RequiredFieldValidator>--%>
                        <asp:TextBox ID="tbxGLComment" runat="server" CssClass="tbxform" Width="260px" ValidationGroup="vgGLResolved" Rows="4" TextMode="MultiLine"></asp:TextBox>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="text-align:center">
                        <asp:Button ID="btnConfGLResolved" runat="server" CssClass="roundCorner" Text="Confirm" onclientclick="return DoValidateForm('vgGLResolved');" Width="100px" Height="40px" />                        
                        <asp:Button ID="btnCloseGLRes" runat="server" Text="Close" Width="100px" Height="40px"/>
                    </td>
                </tr>
            </table>
        </div>
       
    </asp:Panel>
    
    <ajaxToolkit:ModalPopupExtender ID="mpeTEtoGL" runat="server" TargetControlId="cbtnReturnToPDGL" PopupControlID="ModalPanel_TEtoGL" OkControlID="btnCloseTEtoGL" X="450" Y="200" dropshadow="true" BackgroundCssClass="modalBackground" />
    <asp:Panel ID="ModalPanel_TEtoGL" runat="server" Visible="false">
        <div style="width:400px;height:250px;padding: 2px 2px 2px 2px; background-color:lightgray">
            <table style="width:100%">
                <tr>
                    <td style="height:35px; background-color:black; padding: 1px 7px 1px 4px">
                        <span class="glyphicon glyphicon-question-sign" style="color:white"></span>&nbsp;<strong style="color: white">RETURN TO PD GL REMARKS</strong><br>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="vertical-align: top; padding: 1px 7px 1px 4px">
                        TE Comment: <asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server" ControlToValidate="tbxTEtoGL" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgTEtoGL">*</asp:RequiredFieldValidator>
                        <asp:TextBox ID="tbxTEtoGL" runat="server" CssClass="tbxform" Width="260px" ValidationGroup="vgTEtoGL" Rows="4" TextMode="MultiLine"></asp:TextBox>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td style="text-align:center">
                        <asp:Button ID="btnProTEtoGL" runat="server" CssClass="roundCorner" Text="Confirm" onclientclick="return DoValidateForm('vgTEtoGL');" Width="100px" Height="40px" />                        
                        <asp:Button ID="btnCloseTEtoGL" runat="server" Text="Close" Width="100px" Height="40px"/>
                    </td>
                </tr>
            </table>
        </div>
    </asp:Panel>
    <br />
    <div style="float: left;">
        <asp:Button ID="btnPrevPage" runat="server" Text="Previous Page" Width="105" OnClientClick="PrevPage(); return false"/>
    </div>
    <div style="float: right;">
        <asp:Button ID="btnNextPage" runat="server" Text="Next Page" Width="105" OnClientClick="NextPage(); return false" UseSubmitBehavior="False"/>
    </div>
    <div style="text-align: center">
        <asp:Button ID="cbtnReturnToPDGL" runat="server" Text="Return To PD GL" Width="205" Visible="False" />   
        <asp:Button ID="cbtnPMConfirmPEDone" runat="server" Text="Approve" Width="205" Visible="False" />
        <asp:Button ID="cbtnPEApprovePMTurnover" runat="server" Text="Approve" Width="205" Visible="False"/>
        <asp:Button ID="cbtnGLResolvedOPReq" runat="server" Text="RESOLVED" Width="205" onclientclick="return askConfirm('You are about to confirm this request as Resolved, do you want to continue?');" Visible="False" ValidationGroup="vgFormMain"/>

        <%--temporary remove this code (onclientclick="return validateGLProceed();") due to some fields are empty and yet the RFV is not triggering 6/30/2021--%>
        <asp:Button ID="cbtnGLApproveOPReq" runat="server" Text="PROCEED" Width="205" onclientclick="return Validate();" Visible="False" ValidationGroup="vgFormMain"/>
        <asp:Button ID="btnGLInvalidOPReq" runat="server" CssClass="roundCorner" Text="INVALID REQUEST" Width="205" Visible="False" CausesValidation="False"/>
        <asp:Button ID="cbtnPMApproveGLOPReq" runat="server" Text="APPROVE" Width="205" onclientclick="return validateIsHandlingBM();" Visible="False" />
        <asp:Button ID="cbtnPMApproveGLOPReq_Invalid" runat="server" Text="INVALID REQUEST" Width="205" Visible="False" CausesValidation="false"/>
        <asp:Button ID="btnPMSaveData" runat="server" CssClass="roundCorner" Text="SAVE BM DETAILS" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to save this BM Data, do you want to continue?')"/>
        <asp:Button ID="btnPMEndRepair" runat="server" CssClass="roundCorner" Text="END REPAIR" Width="205px" Visible="False" onclientclick="return Validate();"/>
        <asp:Button ID="btnPMTurnovertoPE" runat="server" CssClass="roundCorner" Text="TURNOVER TO PE" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to turnover this request to PE, do you want to continue?')"/>
        <asp:Button ID="btnGLConf" runat="server" CssClass="roundCorner" Text="For GL Confirmation" Width="205px" Visible="False" OnClientClick="return Validate();" ValidateRequestMode="Enabled" />
        <asp:Button ID="btnGLConfirmPMDone" runat="server" CssClass="roundCorner" Text="Confirmed PM Done" Width="205px" Visible="False" OnClientClick="return Validate();"/>
        <asp:Button ID="btnGLReturntoPM" runat="server" CssClass="roundCorner" Text="Return to TE" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to return this request, do you want to continue?')"/>
        <asp:Button ID="btnPMIConfirmedDone" runat="server" CssClass="roundCorner" Text="CONFIRM" Width="205px" Visible="False" onclientclick="return Validate();"/>
        <asp:Button ID="btnPESaveData" runat="server" CssClass="roundCorner" Text="SAVE BM DETAILS" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to save this BM Data, do you want to continue?')"/>
        <asp:Button ID="btnPEEndRepair" runat="server" CssClass="roundCorner" Text="END REPAIR" Width="205px" Visible="False" onclientclick="return Validate();" ValidationGroup="vgFormMain" OnClick="btnPEEndRepair_Click"/>

               <% If lblTurnover.Text = "EE" Or lblTurnover.Text = "PE" Then %>
        <asp:Button ID="btnPETurnovertoCellcon" runat="server" CssClass="roundCorner" Text="TURNOVER TO CELLCON" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to turnover this request to CELLCON Group, do you want to continue?')" OnClick="btnPETurnovertoCellcon_Click"/>
        <asp:Button ID="btnPETurnovertoNinshiki" runat="server" CssClass="roundCorner" Text="TURNOVER TO NINSHIKI" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to turnover this request to NINSHIKI Group, do you want to continue?')" OnClick="btnPETurnovertoNinshiki_Click"/>
        <% End if %>           
        
        <% If lblTurnover.Text = "CC" Or lblTurnover.Text = "VIS" Then %>
        <asp:Button ID="btnPESTurnovertoEE" runat="server" CssClass="roundCorner" Text="TURNOVER TO EE" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to turnover this request to EE Group, do you want to continue?')" OnClick="btnPESTurnovertoEE_Click"/>
        <% End if %>

        <asp:Button ID="btnStartRepair" runat="server" CssClass="roundCorner" Text="Start Repair" Width="136px" Visible="False" />
        <asp:Button ID="btnEndRepair" runat="server" CssClass="roundCorner" Text="End Repair" Width="136px" Visible="False" />
        <asp:Button ID="btnStartMonitoring" runat="server" CssClass="roundCorner" Text="Start Monitoring" Width="161px" Visible="False" />

        <asp:Button ID="btnTEretSktPDGL" runat="server" CssClass="roundCorner" Text="SOCKET PD ON-HOLD BM" OnClientClick="return askConfirm('You are about to SOCKET PD ON-HOLD this BM, do you want to continue?');" Width="161px" Visible="False" />

        <asp:Button ID="btnEndMonitoring" runat="server" CssClass="roundCorner" Text="End Monitoring" Width="161px" Visible="False" />
        <asp:Button ID="btnConfirmRestart" runat="server" CssClass="roundCorner" Text="Confirm/Restart" Width="161px" Visible="False" />
        <asp:Button ID="btnReturnToPM" runat="server" CssClass="roundCorner" Text="Return to TE" Width="161px" Visible="False" />
        <asp:Button ID="btnForICApproval" runat="server" CssClass="roundCorner" Text="For In-Charge Approval" Width="241px" Visible="False" />
        <asp:Button ID="btnApprove" runat="server" CssClass="roundCorner" Text="Approve" Width="132px" Visible="False" />
        <asp:Button ID="btnSave" runat="server" CssClass="roundCorner" Text="Save" Width="132px" Visible="False" />
        <asp:Button ID="btnTurnover" runat="server" CssClass="roundCorner" Text="Turnover" Width="132px" Visible="False" />
        
        <asp:Button ID="btnPrintPDF" runat="server" CssClass="roundCorner" Text="Print BM as PDF" Width="164px" Visible="False" CausesValidation="False" />
        <asp:Button ID="btnPrintExcel" runat="server" CssClass="roundCorner" Text="Print BM as Excel" Width="164px" Visible="False" CausesValidation="False" OnClick="btnPrintExcel_Click"/>        
        <asp:Button ID="btnPrintEMPDF" runat="server" CssClass="roundCorner" Text="Print Evidence as PDF" Width="164px" Visible="False" CausesValidation="False" OnClick="btnPrintEMPDF_Click"/>
        <asp:Button ID="btnPrintEMExcel" runat="server" CssClass="roundCorner" Text="Print Evidence as Excel" Width="164px" Visible="False" CausesValidation="False" OnClick="btnPrintEMExcel_Click"/>
        
        <asp:Button ID="btnAccRetPM" runat="server" CssClass="roundcorner" Text="Return to TE" Width="164px" Visible="False" OnClientClick="return Validate();" CausesValidation="False"/>
        <asp:Button ID="btnPMRetAcc" runat="server" CssClass="roundcorner" Text="Return to Accreditor" Width="164px" Visible="False" OnClientClick="return Validate();" CausesValidation="False"/>
        <asp:Button ID="btnTPM" runat="server" CssClass="" Text="For PM" Width="107px" Visible="False" />
        
        <asp:Button ID="btnUploadEvidence" runat="server" CssClass="roundCorner" Text="UPLOAD" Width="132px" Visible="False" />

        <asp:Button ID="btnOnHold" runat="server" CssClass="roundCorner" Text="ON-HOLD BM" Width="132px" Visible="False" OnClick="btnOnHold_Click" OnClientClick="return askConfirm('You are about to ON-HOLD this BM, do you want to continue?');"/>
        <asp:Button ID="btnContinue" runat="server" CssClass="roundCorner" Text="CONTINUE BM" Width="182px" Visible="False" OnClick="btnContinue_Click" OnClientClick="return askConfirm('You are about to CONTINUE ON-HOLD BM, do you want to continue?');"/>

        <asp:Button ID="btnConfirmPERepairDone" runat="server" CssClass="roundCorner" Text="CONFIRM PE REPAIR DONE" Visible="False" onclientclick="return askConfirm('You are about to Confirm PE Repair is Done, do you want to continue?')"  OnClick="btnConfirmPERepairDone_Click"/>
        <asp:Button ID="btnChangeCurrentPE" runat="server" CssClass="roundCorner" Text="CHANGE CURRENT PE" Visible="False" onclientclick="return askConfirm('You are about to change Current PE, do you want to continue?')" OnClick="btnChangeCurrentPE_Click"/>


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
    </script>
    <div class="modal fade" tabindex="-1" role="dialog" id="modalImage">
	 <div class="modal-dialog" role="document">
	   <div class="modal-content">
			<div class="modal-header">
                <div style="float: left">
                    <h5 class="modal-title"><strong>Evidence Making</strong></h5>
                </div>
				<div style="float: right">
<button type="button" class="close" data-dismiss="modal" aria-label="Close">
                <span aria-hidden="true">&times;</span>
                </button>
				</div>                
			</div>
			<div class="modal-body">
                <div style="width: 100%; margin-left: 10px">
                    <asp:Image ID="mdlImageEM" runat="server" Height="500px" Width="550px" />
                </div>
			</div>
        </div>
      </div>
    </div>
</asp:Content>
