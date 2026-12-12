<%@ Page Title="eRequest" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="eRequest.aspx.vb" Inherits="eMaintenanceSystem.eRequest_FL" %>

<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    <h2>&nbsp;<asp:Label id="userData_Position" runat="server" /> Request</h2>
    <p>You'r are under <asp:Label id="userData_Location" runat="server" /> <asp:Label id="userData_Process" runat="server" /> Process.</p> 
    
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
        
        .css-input50 {
            padding: 1px;
            border: thin solid #ccc;
            width: 50%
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

        .css-input100 {
            padding: 1px;
            border: thin solid #ccc;
            max-width: none;
            width: 100%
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
            width: 100%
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
            width: 30%;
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
            width: 60%;
            height: 30px;
        }

        .css-td70percent {
            font-family: Verdana, Geneva, Tahoma, sans-serif;
            font-size: small;
            width: 70%;
            height: 30px;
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
            border-collapse: separate; 
            border-spacing: 2px;
            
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
        
    </style>
    
    <script type="text/javascript">
        var launch = false;
        function launchModal() 
        {
            launch = true;
        }

        function pageLoad() 
        {
            if (launch) 
            {
                $find("mpeGLInvalidOPReq").show();
                $find("mpePMApproveGLOPReq").show();
                $find("mpePEApprovePMTurnover").show();
                $find("mpePMConfirmPEDone").show();
            }
        }

        function validateGLProceed() {
            if (!$('#<%=rdbGLAndon.ClientID %> input[type=radio]:checked').val() || !$('#<%=rdbGLAndon2.ClientID %> input[type=radio]:checked').val()) {
                alert("No selected GL Andon Or o selected Andon on re-operation");
                return false;
            } else {
                return askConfirm('You are about to Proceed this BM Request, do you want to continue?');
            }
        }

        function UseDummyFrames() {
            if ($('#<%=rbnUseDummyFrames.ClientID %> input[type=radio]:checked').val() == "Yes") {
                document.getElementById('<%=tbxDummyIn.ClientID%>').disabled = false;
                document.getElementById('<%=rbnDummyInUOM.ClientID%>').disabled = false;
                document.getElementById('<%=tbxDummyOut.ClientID%>').disabled = false;      
                document.getElementById('<%=rbnDummyOutUOM.ClientID%>').disabled = false;    //
            }
            else {
                document.getElementById('<%=tbxDummyIn.ClientID%>').disabled = true;
                document.getElementById('<%=rbnDummyInUOM.ClientID%>').disabled = true;
                document.getElementById('<%=tbxDummyOut.ClientID%>').disabled = true;      
                document.getElementById('<%=rbnDummyOutUOM.ClientID%>').disabled = true;     
            }             
        }

        function InspnReqVal() {
            if ($('#<%=rbnInspectionReq.ClientID %> input[type=radio]:checked').val() == "Yes") {

                document.getElementById('<%=tbxLotNoReqForInsp.ClientID%>').value = document.getElementById('<%=tbxLOTNo.ClientID%>').value;
                document.getElementById('<%=tbxDeviceforInspection.ClientID%>').value = document.getElementById('<%=tbxDeviceName.ClientID%>').value;
                
                document.getElementById('<%=rblInspResults.ClientID%>').disabled = false;
                document.getElementById('<%=rblInspResults2.ClientID%>').disabled = false;
                document.getElementById('<%=tbxInspValue.ClientID%>').disabled = false;      
                document.getElementById('<%=tbxInspValue2.ClientID%>').disabled = false;    
            }
            else {
                document.getElementById('<%=tbxLotNoReqForInsp.ClientID%>').value = "";
                document.getElementById('<%=tbxDeviceforInspection.ClientID%>').value = "";

                document.getElementById('<%=rblInspResults.ClientID%>').selectedIndex = 0;
                document.getElementById('<%=rblInspResults2.ClientID%>').selectedIndex = 0;

                document.getElementById('<%=rblInspResults.ClientID%>').disabled = true;
                document.getElementById('<%=rblInspResults2.ClientID%>').disabled = true;
                document.getElementById('<%=tbxInspValue.ClientID%>').disabled = true;      
                document.getElementById('<%=tbxInspValue2.ClientID%>').disabled = true;     
            }             
        }

        function validateRPM(){
            if (document.getElementById('<%=ddlRPMRelAdj.ClientID%>').selectedIndex != 1) {   
                document.getElementById('<%=tbxRPMStandard.ClientID%>').value = "";
                document.getElementById('<%=tbxRPMBefore.ClientID%>').value = "";
                document.getElementById('<%=tbxRPMAfter.ClientID%>').value = "";
                document.getElementById('<%=tbxRPMStandard.ClientID%>').disabled = true;
                document.getElementById('<%=tbxRPMBefore.ClientID%>').disabled = true;
                document.getElementById('<%=tbxRPMAfter.ClientID%>').disabled = true;
            } else {
                document.getElementById('<%=tbxRPMStandard.ClientID%>').disabled = false;
                document.getElementById('<%=tbxRPMBefore.ClientID%>').disabled = false;
                document.getElementById('<%=tbxRPMAfter.ClientID%>').disabled = false;
            }
        }

        function TreatmentVal(ValNo) {            
            var _AccNo = <%=inAccountNo%>;
            var current_datetime = new Date();
            var _Date = current_datetime.getFullYear() + "-" + (current_datetime.getMonth() + 1) + "-" + current_datetime.getDate() + " " + current_datetime.getHours() + ":" + current_datetime.getMinutes() + ":" + current_datetime.getSeconds();
            if (ValNo == "1") {
                
                if (document.getElementById('<%=tbxTreatment1.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy1.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate1.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "2") {
                if (document.getElementById('<%=tbxTreatment2.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy2.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate2.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "3") {
                if (document.getElementById('<%=tbxTreatment3.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy3.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate3.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "4") {
                if (document.getElementById('<%=tbxTreatment4.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy4.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate4.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "5") {
                if (document.getElementById('<%=tbxTreatment5.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy5.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate5.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "6") {
                if (document.getElementById('<%=tbxTreatment6.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy6.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate6.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "7") {
                if (document.getElementById('<%=tbxTreatment7.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy7.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate7.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "8") {
                if (document.getElementById('<%=tbxTreatment8.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy8.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate8.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "9") {
                if (document.getElementById('<%=tbxTreatment9.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy9.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate9.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "10") {
                if (document.getElementById('<%=tbxTreatment10.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy10.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate10.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "11") {
                if (document.getElementById('<%=tbxTreatment11.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy11.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate11.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "12") {
                if (document.getElementById('<%=tbxTreatment12.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy12.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate12.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "13") {
                if (document.getElementById('<%=tbxTreatment13.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy13.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate13.ClientID%>').value = _Date;
                }
            }
            if (ValNo == "14") {
                if (document.getElementById('<%=tbxTreatment14.ClientID%>').value != "") {
                    document.getElementById('<%=tbxTreatmentBy14.ClientID%>').value = _AccNo;
                    document.getElementById('<%=tbxTreatmentDate14.ClientID%>').value = _Date;
                }
            }
        }

        function validateOPQuality() {    
            if (document.getElementById('<%=hfBMTemplate.ClientID%>').value == "FL / ATC Process (PM)") {
                if (document.getElementById('<%=ddlQCDataBefore1.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore2.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore3.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore4.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore5.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore6.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore7.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore8.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore9.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore10.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore11.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore12.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore13.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore14.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore15.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore16.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore17.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataBefore18.ClientID%>').selectedIndex != 0) {
                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "1";
                    document.getElementById('<%=isNotQuality1.ClientID%>').checked = false;
                } else {
                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "";
                }
            }            
            else {
                if (document.getElementById('<%=ddlNoMarkIvertedMarkingBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlICMispossitionBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlMisplacedDoubleMarkingBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlICOrientationBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddl2CutErasedScratchedMarkingBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlWaterStainBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlChippingBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlDamageFrameBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlKerfWidthBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlScratchonLeadsHeatsinkBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlLoadSideCutResidueBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlPackageCrackBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlFluxBridgingBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlForeignMatIbutsoBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlBallBridgingBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlXMarkMixedBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlUnmeltedBallBefore.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlNoBallSmashedBallSizedBefore.ClientID%>').selectedIndex != 0) {
                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "1";
                    document.getElementById('<%=isNotQuality1.ClientID%>').checked = false;
                } else {
                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "";
                }
            }
        }

        function validatePMQuality() {
            if (document.getElementById('<%=hfBMTemplate.ClientID%>').value == "FL / ATC Process (PM)") {
                if (document.getElementById('<%=ddlQCDataAfter1.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter2.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter3.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter4.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter5.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter6.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter7.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter8.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter9.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter10.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter11.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter12.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter13.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter14.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter15.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter16.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter17.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataAfter18.ClientID%>').selectedIndex != 0) {
                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "1";
                    document.getElementById('<%=isNotQuality2.ClientID%>').checked = false;
                } else {
                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "";
                }
            }
            else {
                if (document.getElementById('<%=ddlNoMarkIvertedMarkingAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlICMispossitionAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlMisplacedDoubleMarkingAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlICOrientationAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddl2CutErasedScratchedMarkingAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlWaterStainAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlChippingAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlDamageFrameAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlKerfWidthAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlScratchonLeadsHeatsinkAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlLoadSideCutResidueAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlPackageCrackAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlFluxBridgingAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlForeignMatIbutsoAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlBallBridgingAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlXMarkMixedAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlUnmeltedBallAfter.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlNoBallSmashedBallSizedAfter.ClientID%>').selectedIndex != 0) {
                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "1";
                    document.getElementById('<%=isNotQuality2.ClientID%>').checked = false;
                } else {
                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "";
                }
            }
        }

        function validateGLQuality() {
            if (document.getElementById('<%=hfBMTemplate.ClientID%>').value == "FL / ATC Process (PM)") {
                if (document.getElementById('<%=ddlQCDataQuality1.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality2.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality3.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality4.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality5.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality6.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality7.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality8.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality9.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality10.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality11.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality12.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality13.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality14.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality15.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality16.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality17.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlQCDataQuality18.ClientID%>').selectedIndex != 0) {
                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "1";
                    document.getElementById('<%=isNotQuality3.ClientID%>').checked = false;
                } else {
                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "";
                }
            }
            else {
                if (document.getElementById('<%=ddlNoMarkIvertedMarkingQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlICMispossitionQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlMisplacedDoubleMarkingQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlICOrientationQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddl2CutErasedScratchedMarkingQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlWaterStainQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlChippingQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlDamageFrameQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlKerfWidthQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlScratchonLeadsHeatsinkQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlLoadSideCutResidueQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlPackageCrackQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlFluxBridgingQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlForeignMatIbutsoQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlBallBridgingQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlXMarkMixedQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlUnmeltedBallQuality.ClientID%>').selectedIndex != 0 || document.getElementById('<%=ddlNoBallSmashedBallSizedQuality.ClientID%>').selectedIndex != 0) {
                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "1";
                    document.getElementById('<%=isNotQuality3.ClientID%>').checked = false;
                } else {
                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "";
                }
            }
        }

        function ValidateIsNotQuality1() {
            if (document.getElementById('<%=hfBMTemplate.ClientID%>').value == "FL / ATC Process (PM)") {
                if (document.getElementById('<%=isNotQuality1.ClientID%>').checked) {
                    document.getElementById('<%=ddlQCDataBefore1.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore2.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore3.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore4.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore5.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore6.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore7.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore8.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore9.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore10.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore11.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore12.ClientID%>').selectedIndex = 0;

                    document.getElementById('<%=ddlQCDataBefore13.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore14.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore15.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore16.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore17.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataBefore18.ClientID%>').selectedIndex = 0;

                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "1";
                } else {
                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "";
                }
            }
            else {
                if (document.getElementById('<%=isNotQuality1.ClientID%>').checked) {
                    document.getElementById('<%=ddlNoMarkIvertedMarkingBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlICMispossitionBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlMisplacedDoubleMarkingBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlICOrientationBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddl2CutErasedScratchedMarkingBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlWaterStainBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlChippingBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlDamageFrameBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlKerfWidthBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlScratchonLeadsHeatsinkBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlLoadSideCutResidueBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlPackageCrackBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlFluxBridgingBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlForeignMatIbutsoBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlBallBridgingBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlXMarkMixedBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlUnmeltedBallBefore.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlNoBallSmashedBallSizedBefore.ClientID%>').selectedIndex = 0;

                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "1";
                } else {
                    document.getElementById('<%=isNotQualityFound.ClientID%>').value = "";
                }
            }
        }

        function ValidateIsNotQuality2() {
            if (document.getElementById('<%=hfBMTemplate.ClientID%>').value == "FL / ATC Process (PM)") {
                if (document.getElementById('<%=isNotQuality2.ClientID%>').checked) {
                    document.getElementById('<%=ddlQCDataAfter1.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter2.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter3.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter4.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter5.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter6.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter7.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter8.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter9.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter10.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter11.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter12.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter13.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter14.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter15.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter16.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter17.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataAfter18.ClientID%>').selectedIndex = 0;

                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "1";
                } else {
                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "";
                }
            }
            else {
                if (document.getElementById('<%=isNotQuality2.ClientID%>').checked) {
                    document.getElementById('<%=ddlNoMarkIvertedMarkingAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlICMispossitionAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlMisplacedDoubleMarkingAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlICOrientationAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddl2CutErasedScratchedMarkingAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlWaterStainAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlChippingAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlDamageFrameAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlKerfWidthAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlScratchonLeadsHeatsinkAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlLoadSideCutResidueAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlPackageCrackAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlFluxBridgingAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlForeignMatIbutsoAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlBallBridgingAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlXMarkMixedAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlUnmeltedBallAfter.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlNoBallSmashedBallSizedAfter.ClientID%>').selectedIndex = 0;

                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "1";
                } else {
                    document.getElementById('<%=isNotQualityFound2.ClientID%>').value = "";
                }
            }
        }

        function ValidateIsNotQuality3() {
            if (document.getElementById('<%=hfBMTemplate.ClientID%>').value == "FL / ATC Process (PM)") {
                if (document.getElementById('<%=isNotQuality3.ClientID%>').checked) {
                    document.getElementById('<%=ddlQCDataQuality1.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality2.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality3.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality4.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality5.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality6.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality7.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality8.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality9.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality10.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality11.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality12.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality13.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality14.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality15.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality16.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality17.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlQCDataQuality18.ClientID%>').selectedIndex = 0;

                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "1";
                } else {
                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "";
                }
            }
            else {
                if (document.getElementById('<%=isNotQuality3.ClientID%>').checked) {
                    document.getElementById('<%=ddlNoMarkIvertedMarkingQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlICMispossitionQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlMisplacedDoubleMarkingQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlICOrientationQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddl2CutErasedScratchedMarkingQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlWaterStainQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlChippingQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlDamageFrameQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlKerfWidthQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlScratchonLeadsHeatsinkQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlLoadSideCutResidueQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlPackageCrackQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlFluxBridgingQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlForeignMatIbutsoQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlBallBridgingQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlXMarkMixedQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlUnmeltedBallQuality.ClientID%>').selectedIndex = 0;
                    document.getElementById('<%=ddlNoBallSmashedBallSizedQuality.ClientID%>').selectedIndex = 0;

                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "1";
                } else {
                    document.getElementById('<%=isNotQualityFound3.ClientID%>').value = "";
                }
            }
        }

        function validateEMaking() {
            if (document.getElementById('<%=tbxBMEvidence_Desc.ClientID%>').value == "") {
                alert("Evidence Remarks field is empty, please try again.");
                return false;
            } else if (document.getElementById('<%=tbxBMEvidence_Category.ClientID%>').selectedIndex  == 0) {
                alert("No selected category, please try again.");
                return false;
            } else if (document.getElementById('<%=oFile.ClientID%>').value == "") {
                alert("No selected file to upload, please try again.");
                return false;
            } else {
                return askConfirm('You are about to Upload Evidence for this BM Request, do you want to continue?');
            }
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

    <link href="../../Content/vendor/select2/select2.min.css" rel="stylesheet" />

    <script src="../../Scripts/vendor/select2/select2.min.js"></script>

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
  
    <ajaxToolkit:Tabcontainer id="TabContainer1" runat="server" activetabindex="5" width="100%">
        
        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel1" ID="tpDetailsOfRequest" Visible="false">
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
                    <br />
                    <table style="width: 100%">
                        <tr>
                            <td colspan="2" style="vertical-align: top">
                                <table class="nav-justified">
                                    <tr>
                                        <td class="auto-style1">MACHINE NO:<asp:RequiredFieldValidator ID="rfvddlMCNo" runat="server" ControlToValidate="ddlMCNo"  ErrorMessage="[DOR] - No Selected Machine" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:DropDownList ID="ddlMCNo" runat="server" AutoPostBack="True" CssClass="form-control input-sm css-combobox50"  ValidationGroup="vgFormMain" OnSelectedIndexChanged="ddlMCNo_SelectedIndexChanged1">
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">PM CATEGORY:<asp:RequiredFieldValidator ID="rfvPMCategory" runat="server" ControlToValidate="ddlBMCategory" ErrorMessage="[DOR] - No Selected PM Category" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:DropDownList ID="ddlBMCategory" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">MACHINE STATUS:<asp:RequiredFieldValidator ID="rfvddlMCStatus" runat="server" ControlToValidate="ddlMCStatus" ErrorMessage="[DOR] - No Selected Machine Status" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td> <asp:DropDownList ID="ddlSubProcess" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain" Visible="False">
                                            </asp:DropDownList>
                                            <asp:DropDownList ID="ddlMCStatus" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain">
                                                <asp:ListItem Value="0">Select</asp:ListItem>
                                                <asp:ListItem Value="Running">Running</asp:ListItem>
                                                <asp:ListItem Value="Stop">Stop</asp:ListItem>
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">MACHINE TYPE:</td>
                                        <td>
                                            <asp:TextBox ID="tbxMCType" runat="server" CssClass="css-input50" Enabled="False"></asp:TextBox>
                                            <asp:HiddenField ID="hfBMTemplate" runat="server"></asp:HiddenField>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">REQUEST ITEM:<asp:RequiredFieldValidator ID="rfvddlRequestItem" runat="server" ControlToValidate="ddlRequestItem" ErrorMessage="[DOR] - No Selected Request Item" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:DropDownList ID="DDLOPBMUnitID" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain" Visible="False">
                                            </asp:DropDownList>
                                            <asp:DropDownList ID="ddlRequestItem" runat="server" CssClass="form-control input-sm" ValidationGroup="vgFormMain" AutoPostBack="True" OnSelectedIndexChanged="ddlRequestItem_SelectedIndexChanged">
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">KANAGATA NO:<%if (Me.hfBMTemplate.Value = "FL / ATC Process (PM)") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator12" runat="server" ControlToValidate="tbxKanagataNo"  ErrorMessage="[DOR] - Kanagata No. Field is Empty" ForeColor="Red" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End If %></td>
                                        <td>
                                            <asp:TextBox ID="tbxKanagataNo" runat="server" CssClass="css-input50" Enabled="False"></asp:TextBox>
                                        </td>
                                    </tr>
                                </table>
                            </td>
                            <td style="width: 4%">&nbsp;</td>
                            <td colspan="2" style="width: 48%; vertical-align: top">
                                <table class="nav-justified">
                                    <tr>
                                        <td class="auto-style1">LOT NO:<asp:RequiredFieldValidator ID="rfvLOTNo" runat="server" ControlToValidate="tbxLOTNo" ErrorMessage="[DOR] - LOT Number Field is Empty" ForeColor="Red" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxLOTNo" runat="server" AutoPostBack="True"  CssClass="css-input50" onkeydown="return false;" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">DEVICE NAME:<asp:RequiredFieldValidator ID="rfvDeviceName" runat="server" ControlToValidate="tbxDeviceName" ErrorMessage="[DOR] - Device Name Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxDeviceName" runat="server" CssClass="css-input50" onkeydown="return false;" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">PACKAGE NAME:<asp:RequiredFieldValidator ID="rfvPKGName" runat="server" ControlToValidate="tbxPKGName" ErrorMessage="[DOR] - Package Name Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                        </td>
                                        <td>
                                            <asp:TextBox ID="tbxPKGName" runat="server" CssClass="css-input50"  onkeydown="return false;" ValidationGroup="vgFormMain" ReadOnly="True"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">
                                            INPUT QR CODE:</td>
                                        <td>
                                            <asp:TextBox ID="tbxAcceptQRCode" runat="server" AutoPostBack="True" ForeColor="Black"></asp:TextBox>
                                        </td>
                                    </tr>
                                </table>
                            </td>
                        </tr>
                        <tr>
                            <td class="auto-style7">
                                &nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                            <td class="css-header" colspan="5">REQUEST CONTENT</td>
                        </tr>
                        <tr>
                            <td class="auto-style7">&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                            <td colspan="2" style="vertical-align:top">
                                <table style="width: 100%">
                                    <tr>
                                        <td class="auto-style1">Date of Occurrence:</td>
                                        <td>
                                            <asp:TextBox ID="tbxDateOfOccurrence" runat="server" CssClass="css-input50" Enabled="False" ReadOnly="True">-----------</asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1">NG Detection Circumtances:<asp:RequiredFieldValidator ID="rfvddlNGDetectionCircumtances" runat="server" ControlToValidate="ddlNGDetectionCircumtances" ErrorMessage="[DOR] - No Selected NG Detection Circumtances" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain" >*</asp:RequiredFieldValidator></td>
                                        <td>
                                            <asp:DropDownList ID="ddlNGDetectionCircumtances" runat="server" CssClass="css-combobox50" ValidationGroup="vgFormMain">
                                                <asp:ListItem Value="0">Select</asp:ListItem>
                                                <asp:ListItem Value="Alarm Occurs">Alarm Occurs</asp:ListItem>
                                                <asp:ListItem>BM Occurs</asp:ListItem>
                                                <asp:ListItem>Ninshiki NG</asp:ListItem>
                                                <asp:ListItem>OP Inspection</asp:ListItem>
                                                <asp:ListItem>QC Inspection</asp:ListItem>
                                                <asp:ListItem>Others</asp:ListItem>
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td style="vertical-align:top" class="auto-style1">Request Content:<!--<asp:RequiredFieldValidator ID="rfvRequestContent" runat="server" ControlToValidate="tbxRequestContent" ErrorMessage="[DOR] - Request Content Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>--></td>
                                        <td>
                                            <asp:TextBox ID="tbxRequestContent" runat="server" CssClass="css-textarea100" Columns="40" Rows="5" TextMode="MultiLine" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                    </tr>                                    
                                    <tr>
                                        <td class="auto-style1">Occurrence Frequency:<asp:RequiredFieldValidator ID="rfvOccurrenceFreq" runat="server" ControlToValidate="tbxOccurrenceFreq" ErrorMessage="[DOR] - Occurrence Frequency Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxOccurrenceFreq" runat="server" CssClass="css-input50" ValidationGroup="vgFormMain"></asp:TextBox> &nbsp;<asp:TextBox ID="tbxOccurrenceFreqQty" runat="server" CssClass="css-input10"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator3" runat="server" ControlToValidate="tbxOccurrenceFreqQty" ErrorMessage="[DOR] - Occurrence Frequency Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> / <asp:TextBox ID="tbxOccurrenceFreqLotFrame" runat="server" CssClass="css-input10"></asp:TextBox><asp:RequiredFieldValidator ID="RequiredFieldValidator2" runat="server" ControlToValidate="tbxOccurrenceFreqLotFrame" ErrorMessage="[DOR] - Occurrence Frequency Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                            <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender6" runat="server" TargetControlID="tbxOccurrenceFreqQty" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender5" />
                                            <ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender7" runat="server" TargetControlID="tbxOccurrenceFreqLotFrame" FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender5" />
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label ID="lblBMStatusID" runat="server" Visible="False" Text="0"></asp:Label></td>
                                        <td><asp:Label ID="lblbmID" runat="server" Visible="False"></asp:Label>
                                            <asp:TextBox ID="tbxMCTemp" runat="server" CssClass="css-nocolor"></asp:TextBox>
                                            <asp:Label ID="lblTotalStopTime" runat="server" Visible="False"></asp:Label><asp:Label ID="d" runat="server" Visible="False"></asp:Label><asp:Label ID="lblbmIDONHOLD" runat="server" Visible="False"></asp:Label><asp:Label ID="lblLastBMStop" runat="server" Visible="False"></asp:Label><asp:Label ID="lblLastBMContinue" runat="server" Visible="False"></asp:Label> <asp:TextBox ID="tbxIsHandlingBM" runat="server" Text="0" CssClass="css-nocolor"></asp:TextBox>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td class="auto-style1"><asp:Label ID="lblSession" runat="server" Visible="False"></asp:Label></td>
                                        <td><asp:Label ID="lblTurnover" runat="server" Visible="False" /></td>
                                    </tr>
                                    <% If lblTurnover.Text = "CC" Or lblTurnover.Text = "VIS" Then %>
                                    <tr>
                                        <td style="color:red; font-weight:500"><strong>Status:</strong></td><td><strong>ONGOING PES REPAIR</strong> </td>

                                    </tr>
                                    <% end if %>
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
                                    <tr><td>&nbsp</td><td></td></tr>
                                    <% End If %>
                                </table>
                            </td>
                            <td style="vertical-align: top">
                                &nbsp;</td>
                            <td colspan="2" style="vertical-align: top">
                                <table style="width: 100%">
                                    <tr>
                                        <td class="auto-style1">AQI<asp:RequiredFieldValidator ID="rfvddlNGDetectionCircumtances0" runat="server" ControlToValidate="rdbAQI" ErrorMessage="[DOR] - No AQI selected" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbAQI" runat="server" RepeatDirection="Horizontal">
                                                <asp:ListItem>With</asp:ListItem>
                                                <asp:ListItem>Without</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>OP Andon<asp:RequiredFieldValidator ID="rfvddlNGDetectionCircumtances1" runat="server" ControlToValidate="rdbAndon" ErrorMessage="[DOR] - No OP Andon selected" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbAndon" runat="server" RepeatDirection="Horizontal">
                                                <asp:ListItem>With</asp:ListItem>
                                                <asp:ListItem>Without</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>GL Andon<%If userData_Position.Text = "GL" And lblBMStatusID.Text = "1" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator236" runat="server" ControlToValidate="rdbGLAndon" ErrorMessage="[DOR] - No GL Andon selected" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> <%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbGLAndon" runat="server" RepeatDirection="Horizontal" Enabled="False">
                                                <asp:ListItem Value="With">With</asp:ListItem>
                                                <asp:ListItem Value="Without">Without</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td>Andon on re-operation<%If userData_Position.Text = "GL" And lblBMStatusID.Text = "1" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator237" runat="server" ControlToValidate="rdbGLAndon2" ErrorMessage="[DOR] - No Andon Re-operation selected" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><%End If %></td>
                                        <td>
                                            <asp:RadioButtonList ID="rdbGLAndon2" runat="server" RepeatDirection="Horizontal" Enabled="False">
                                                <asp:ListItem Value="With">With</asp:ListItem>
                                                <asp:ListItem Value="Without">Without</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td></td>
                                        <td>&nbsp;</td>
                                    </tr>
                                </table>
                            </td>
                        </tr>                        
                        
                    </table>
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>
        
        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel2" ID="tpDetailsofPM" Visible="false">
            <headertemplate>DETAILS OF PM</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlDetailsofPM" runat="server">
                    <div>
                    <table style="width: 100%">
                        <tr>
                            <td class="css-header">CAUSE AND INVESTIGATION</td>
                        </tr>
                        <tr>
                            <td style="width: 100%">
                                <table style="width: 100%">
                                    <tr>
                                        <td class="css-td10percent">CONDITION:<asp:RequiredFieldValidator ID="rfvSituation" runat="server" ControlToValidate="tbxSituation" ErrorMessage="[DOP] - Condition Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
&nbsp;</td>
                                        <td class="css-td90percent"><asp:TextBox ID="tbxSituation" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="css-td10percent">WHY 1: <asp:RequiredFieldValidator ID="rfvWhy1" runat="server" ControlToValidate="tbxWhy1" ErrorMessage="[DOP] - Why 1 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxWhy1" runat="server" cssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="css-td10percent">WHY 2: <asp:RequiredFieldValidator ID="rfvWhy2" runat="server" ControlToValidate="tbxWhy2" ErrorMessage="[DOP] - Why 2 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxWhy2" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="css-td10percent">WHY 3: <asp:RequiredFieldValidator ID="rfvWhy3" runat="server" ControlToValidate="tbxWhy2" ErrorMessage="[DOP] - Why 3 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td><asp:TextBox ID="tbxWhy3" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td class="css-td10percent">WHY 4:<asp:RequiredFieldValidator ID="RequiredFieldValidator8" runat="server" ControlToValidate="ddlWhy4" ErrorMessage="[DOP] - No Selected Why 4 Field" ForeColor="Red" InitialValue="0"  SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                        <td>
                                            <asp:DropDownList ID="ddlWhy4" runat="server" CssClass="css-combobox80" AutoPostBack="true" OnSelectedIndexChanged="ddlWhy4_SelectedIndexChanged">
                                            </asp:DropDownList></td>
                                    </tr>
                                </table>                                                    

                            </td>
                        </tr>
                        <tr><td>&nbsp;</td></tr>
                        <tr><td>&nbsp;</td></tr>
                        <tr>
                            <td>
                                <table style="padding: 1px">
                                    <tr>
                                        <td style="width:33%; vertical-align: top">
                                            <table class="css-tablewBorder" border="1">
                                                <tr>
                                                    <td class="css-td70percent">Use of Dummy Frames: </td>
                                                    <td class="css-td30percent">
                                                        <asp:RadioButtonList ID="rbnUseDummyFrames" runat="server" RepeatColumns="1" CssClass="css-normalfont;" BorderStyle="None" onchange="UseDummyFrames();">
                                                            <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                            <asp:ListItem Value="No" Selected="True">No</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Dummy In: <% If rbnUseDummyFrames.SelectedValue = "Yes" Then %><asp:RequiredFieldValidator ID="rfvDummyInUOM" runat="server" ControlToValidate="tbxDummyIn" ErrorMessage="[DOP] - Dummy IN Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End if %><br><asp:TextBox ID="tbxDummyIn" runat="server" CssClass="css-input80" Enabled ="False"></asp:TextBox> </td>
                                                    <td style="text-align:left">
                                                        <asp:RadioButtonList ID="rbnDummyInUOM" runat="server" RepeatColumns="1" CssClass="css-normalfont">
                                                            <asp:ListItem Value="Frame" Selected="True">Frame</asp:ListItem>
                                                            <asp:ListItem Value="Pcs">Pcs</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Dummy Out: <% If rbnUseDummyFrames.SelectedValue = "Yes" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator7" runat="server" ControlToValidate="tbxDummyOut" ErrorMessage="[DOP] - Dummy OUT Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End if %><br><asp:TextBox ID="tbxDummyOut" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                                    <td>
                                                        <asp:RadioButtonList ID="rbnDummyOutUOM" runat="server" RepeatColumns = "1"  CssClass="css-normalfont">
                                                            <asp:ListItem Selected="True">Frame</asp:ListItem>
                                                            <asp:ListItem>Pcs</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Dropped Work: </td>
                                                    <td>
                                                        <asp:DropDownList ID="rbnDroppedWork" runat="server" CssClass="css-combobox100" AutoPostBack="true" OnSelectedIndexChanged="rbnDroppedWork_SelectedIndexChanged">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="With">With</asp:ListItem>
                                                            <asp:ListItem Value="Without">Without</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td colspan="2" style="width:100%; vertical-align: top">
                                                        <table class="css-table">
                                                            <tr>
                                                                <td class="css-td30percent">Before PM:</td>
                                                                <td class="css-td70percent"><asp:TextBox ID="tbxDroppedWorkBeforePM" runat="server" CssClass="css-input80" Enabled="false"></asp:TextBox></td>
                                                            </tr>
                                                            <tr>
                                                                <td>After PM:</td>
                                                                <td><asp:TextBox ID="tbxDroppeWorkAfterPM" runat="server"  CssClass="css-input80"  Enabled="false"></asp:TextBox></td>
                                                            </tr>
                                                        </table>
                                                    </td>
                                                </tr>
                                                <!--<tr><td>&nbsp;</td><td>&nbsp;</td></tr>-->
                                                <tr>
                                                    <td colspan="2">
                                                        <table class="css-table">
                                                            <tr>
                                                                <td colspan="2">Value of Condition Before and After Adjustment</td>
                                                            </tr>
                                                            <tr>
                                                                <td class="css-td50percent">Item/Value Checked: </td>
                                                                <td class="css-td50percent"><asp:TextBox ID="tbxItemValueChecked" runat="server" CssClass="css-input70"></asp:TextBox></td>
                                                            </tr>
                                                            <tr>
                                                                <td >Changed/Checked Value: </td>
                                                                <td><asp:TextBox ID="tbxChangedValueChecked" runat="server" CssClass="css-input70"></asp:TextBox></td>
                                                            </tr>
                                                        </table>
                                                    </td>
                                                </tr>
                                                <!--<tr>
                                                    <td>&nbsp;</td>
                                                    <td>&nbsp;</td>
                                                </tr>-->
                                            </table>
                                        </td>
                                        <td style="width:33%; vertical-align: top">
                                            <table style="width:100%" class="css-tablewBorder" border="1">
                                                <tr>
                                                    <td class="css-td70percent">Request for SAT Inspection:</td>
                                                    <td class="css-td30percent">
                                                        <asp:RadioButtonList ID="rbnReqSATInsp" runat="server" RepeatColumns="1" CssClass="css-normalfont" OnSelectedIndexChanged="rbnReqSATInsp_SelectedIndexChanged" AutoPostBack="True">
                                                            <asp:ListItem Value="With">With</asp:ListItem> 
                                                            <asp:ListItem Value="Without" Selected="True">Without</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td><asp:Label runat="server" ID="lblSatInsRes" Text="SAT Inspection Result:" /> <% if rbnReqSATInsp.SelectedValue = "With"Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator6" runat="server" ControlToValidate="tbxSATInspResult" ErrorMessage="[DOP] - SAT Inspection Result Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End If  %><br><asp:TextBox ID="tbxSATInspResult" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                                    <td>
                                                        <asp:RadioButtonList ID="rbnSATInspResultStatus" runat="server" RepeatColumns="1" CssClass="css-normalfont" AutoPostBack="true" OnSelectedIndexChanged="rbnSATInspResultStatus_SelectedIndexChanged">
                                                            <asp:ListItem Value="Passed">Passed</asp:ListItem>
                                                            <asp:ListItem Value="Failed">Failed</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Check Sensor Color and No.<%if (Me.hfBMTemplate.Value = "FL / ATC Process (PM)") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator15" runat="server" ControlToValidate="rbnCheckSensorColorNo" ErrorMessage="[DOP] - No Selected Check Sensor Color and No." ForeColor="Red" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End If %></td>
                                                    <td>
                                                        <asp:DropDownList ID="rbnCheckSensorColorNo" runat="server" CssClass="css-combobox100">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Passed">Passed</asp:ListItem>
                                                            <asp:ListItem Value="Failed">Failed</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Check Sensor Reaction<%if (Me.hfBMTemplate.Value = "FL / ATC Process (PM)") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator16" runat="server" ControlToValidate="rbnCheckSensorReaction" ErrorMessage="[DOP] - No Selected Check Sensor Reaction" ForeColor="Red" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End If %></td>
                                                    <td>
                                                        <asp:DropDownList ID="rbnCheckSensorReaction" runat="server" CssClass="css-combobox100">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Passed">Passed</asp:ListItem>
                                                            <asp:ListItem Value="Failed">Failed</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Motion of Safety Cover Switch<asp:RequiredFieldValidator ID="RequiredFieldValidator14" runat="server" ControlToValidate="rbnMotionSafetyCoverSwitch" ErrorMessage="[DOP] - No Selected Motion of Safety Cover Switch" ForeColor="Red" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                                    <td>
                                                        <asp:DropDownList ID="rbnMotionSafetyCoverSwitch" runat="server" CssClass="css-combobox100">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Passed">Passed</asp:ListItem>
                                                            <asp:ListItem Value="Failed">Failed</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>RPM Related Adjustment</td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlRPMRelAdj" runat="server" CssClass="css-combobox100" onchange="validateRPM();">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                            <asp:ListItem Value="No">No</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align:right">Standard</td>
                                                    <td>
                                                        <asp:TextBox runat="server" ID="tbxRPMStandard" Enabled="false"></asp:TextBox>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align:right">Before</td>
                                                    <td>
                                                        <asp:TextBox runat="server" ID="tbxRPMBefore" Enabled="false"></asp:TextBox>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td style="text-align:right">After</td>
                                                    <td>
                                                        <asp:TextBox runat="server" ID="tbxRPMAfter" Enabled="false"></asp:TextBox>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Check 5S After PM Work:<asp:RequiredFieldValidator ID="RequiredFieldValidator13" runat="server" ControlToValidate="rbnCheck5SAfterPMWork" ErrorMessage="[DOP] - No Selected Check 5S After PM Work" ForeColor="Red" SetFocusOnError="True" InitialValue="0" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                                    <td>
                                                        <asp:DropDownList ID="rbnCheck5SAfterPMWork" runat="server" CssClass="css-combobox100">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Passed">Passed</asp:ListItem>
                                                            <asp:ListItem Value="Failed">Failed</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Selcon Registration: <br><asp:TextBox ID="tbxSelconRegValue" runat="server" CssClass="css-combobox100"></asp:TextBox></td>
                                                    <td>
                                                        <asp:DropDownList ID="rbnSelconReg" runat="server" CssClass="css-combobox100">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Passed">Passed</asp:ListItem>
                                                            <asp:ListItem Value="Failed">Failed</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Previous Adj Emp No.: <br><asp:TextBox ID="tbxPrevAdjValue" runat="server" CssClass="css-combobox100"></asp:TextBox></td>
                                                    <td>
                                                        <asp:DropDownList ID="rbnPrevAdjStatus" runat="server" CssClass="css-combobox100">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="With">With</asp:ListItem>
                                                            <asp:ListItem Value="Without">Without</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                            </table>
                                        </td>
                                        <td style="width:33%; vertical-align:top">
                                            <table class="css-tablewBorder" border="1">
                                                <tr>
                                                    <td class="css-td60percent">Inspection Request:</td>
                                                    <td class="css-td40percent">
                                                        <asp:RadioButtonList ID="rbnInspectionReq" runat="server" RepeatColumns="1" CssClass="css-normalfont" onchange="InspnReqVal();">
                                                            <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                            <asp:ListItem Value="No" Selected="True">No</asp:ListItem>
                                                        </asp:RadioButtonList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td class="auto-style3">Insp Qty Needed</td>
                                                    <td class="auto-style3"><asp:TextBox ID="tbxInspQtyNeeded" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td>Check Item:</td>
                                                    <td><asp:TextBox ID="tbxCheckItem" runat="server" CssClass="css-input100"></asp:TextBox><br><asp:TextBox ID="tbxCheckItem1" runat="server" CssClass="css-input100"></asp:TextBox><br><asp:TextBox ID="tbxCheckItem2" runat="server" CssClass="css-input100"></asp:TextBox><br><asp:TextBox ID="tbxCheckItem3" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td>Request to (PD empl.):</td>
                                                    <td><asp:TextBox ID="tbxRequesttoPD" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td>PD Confirmation</td>
                                                    <td><asp:TextBox ID="tbxPDConfirmation" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        Inspection From:<br/>
                                                        <asp:DropDownList ID="rblInspResults" runat="server" CssClass="css-space" Enabled="false" AutoPostBack="true" OnSelectedIndexChanged="rblInspResults_SelectedIndexChanged">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Frame">Frame</asp:ListItem>
                                                            <asp:ListItem Value="Wafer">Wafer</asp:ListItem>
                                                            <asp:ListItem Value="Ring">Ring</asp:ListItem>
                                                            <asp:ListItem Value="Tray">Tray</asp:ListItem>
                                                            <asp:ListItem Value="Tube">Tube</asp:ListItem>
                                                            <asp:ListItem Value="Pcs">Pcs</asp:ListItem>
                                                            <asp:ListItem Value="Cassette">Cassette</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td><asp:TextBox ID="tbxInspValue" runat="server" CssClass="css-input100" Enabled="false"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td>
                                                        Inspection To:<br/>
                                                        <asp:DropDownList ID="rblInspResults2" runat="server" CssClass="css-space" Enabled="false" AutoPostBack="true" OnSelectedIndexChanged="rblInspResults2_SelectedIndexChanged">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="Frame">Frame</asp:ListItem>
                                                            <asp:ListItem Value="Wafer">Wafer</asp:ListItem>
                                                            <asp:ListItem Value="Ring">Ring</asp:ListItem>
                                                            <asp:ListItem Value="Tray">Tray</asp:ListItem>
                                                            <asp:ListItem Value="Tube">Tube</asp:ListItem>
                                                            <asp:ListItem Value="Pcs">Pcs</asp:ListItem>
                                                            <asp:ListItem Value="Cassette">Cassette</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td><asp:TextBox ID="tbxInspValue2" runat="server" CssClass="css-input100" Enabled="false"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td>Inspection Results:</td>
                                                    <td><asp:TextBox ID="tbxInspResults" runat="server" CssClass="css-input100"></asp:TextBox></td>
                                                </tr>
                                                <tr>
                                                    <td>PD Treatment/Incharge:</td>
                                                    <td><asp:TextBox ID="tbxPDTreatmentIncharge" runat="server" CssClass="css-input100"></asp:TextBox></td>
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

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel3" ID="tpTreatmentCountermeasure" Visible="false">
            <headertemplate>TREATMENT</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlTreatmentCMeasure" runat="server">
                    <div> 
                        <table class="css-table">
                            <tr><td colspan="6" class="css-header">TREATMENT</td></tr>
                            <tr><td style="width:10%"></td><td style="width:40%">&nbsp;</td><td style="width:10%">Emp #</td><td style="width:20%">DATE</td><td style="width:10%">BEFORE</td><td style="width:10%">AFTER</td></tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 1: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe1" runat="server" TargetControlID="tbxTreatment1" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('1');"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation0" runat="server" ControlToValidate="tbxTreatment1" ErrorMessage="[TREATMENT] - Treatment Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"  ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"  ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore1" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation3" runat="server" ControlToValidate="tbxTreatmentBefore1" ErrorMessage="[TREATMENT] - Treatment 1 Before Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter1" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation6" runat="server" ControlToValidate="tbxTreatmentAfter1" ErrorMessage="[TREATMENT] - Treatment 1 After Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 2: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe2" runat="server" TargetControlID="tbxTreatment2" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('2');"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation1" runat="server" ControlToValidate="tbxTreatment2" ErrorMessage="[TREATMENT] - Treatment 2 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"  ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore2" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation4" runat="server" ControlToValidate="tbxTreatmentBefore2" ErrorMessage="[TREATMENT] - Treatment 2 Before Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter2" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation7" runat="server" ControlToValidate="tbxTreatmentAfter2" ErrorMessage="[TREATMENT] - Treatment 2 After Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 3: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe3" runat="server" TargetControlID="tbxTreatment3" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('3');"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation2" runat="server" ControlToValidate="tbxTreatment3" ErrorMessage="[TREATMENT] - Treatment 3 Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" ReadOnly="True"  /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" ReadOnly="True"  /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore3" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation5" runat="server" ControlToValidate="tbxTreatmentBefore3" ErrorMessage="[TREATMENT] - Treatment 3 Before Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter3" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox>
                                    <asp:RequiredFieldValidator ID="rfvSituation8" runat="server" ControlToValidate="tbxTreatmentAfter3" ErrorMessage="[TREATMENT] - Treatment 3 After Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 4: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe4" runat="server" TargetControlID="tbxTreatment4" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /> <asp:TextBox ID="tbxTreatment4" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('4');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy4" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate4" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore4" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter4" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 5: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe5" runat="server" TargetControlID="tbxTreatment5" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment5" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('5');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy5" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate5" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore5" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter5" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top;">Treatment 6: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe6" runat="server" TargetControlID="tbxTreatment6" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment6" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('6');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy6" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate6" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore6" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter6" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top" class="auto-style2">Treatment 7: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe7" runat="server" TargetControlID="tbxTreatment7" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment7" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('7');"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style2"><asp:TextBox ID="tbxTreatmentBy7" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top" class="auto-style2"><asp:TextBox ID="tbxTreatmentDate7" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top" class="auto-style2"><asp:TextBox ID="tbxTreatmentBefore7" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top" class="auto-style2"><asp:TextBox ID="tbxTreatmentAfter7" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 8: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe8" runat="server" TargetControlID="tbxTreatment8" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment8" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('8');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy8" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate8" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore8" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter8" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 9: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe9" runat="server" TargetControlID="tbxTreatment9" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment9" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('9');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy9" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate9" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore9" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter9" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 10: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe10" runat="server" TargetControlID="tbxTreatment10" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment10" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('10');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy10" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate10" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore10" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter10" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 11: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe11" runat="server" TargetControlID="tbxTreatment11" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment11" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('11');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy11" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate11" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore11" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter11" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 12: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe12" runat="server" TargetControlID="tbxTreatment12" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment12" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('12');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy12" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate12" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore12" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter12" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 13: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe13" runat="server" TargetControlID="tbxTreatment13" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment13" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('13');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy13" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate13" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore13" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter13" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr>
                                <td style="vertical-align:top">Treatment 14: </td>
                                <td style="vertical-align:top; padding:1px 1px 1px 1px"><ajaxToolkit:FilteredTextBoxExtender ID="ftbe14" runat="server" TargetControlID="tbxTreatment14" ValidChars=" +-" FilterType="Numbers, LowercaseLetters, UppercaseLetters, Custom" /><asp:TextBox ID="tbxTreatment14" runat="server" CssClass="css-input90" Columns="40" Rows="3" TextMode="MultiLine" onchange="TreatmentVal('14');"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBy14" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentDate14" runat="server" CssClass="css-input90" ReadOnly="True" /> </td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentBefore14" runat="server" CssClass="css-input80"></asp:TextBox></td>
                                <td style="vertical-align:top"><asp:TextBox ID="tbxTreatmentAfter14" runat="server" CssClass="css-input80"></asp:TextBox></td>
                            </tr>
                            <tr><td colspan="6">&nbsp;</td></tr>
                            <tr><td colspan="6"><strong>Treatment to major cause/content of countermeasure</strong></td></tr>
                            <tr>
                                <td>Major Treatment: </td>
                                <td colspan="5"><asp:TextBox runat="server" ID="tbxMajorTreatment" Width="300px"/><asp:RequiredFieldValidator ID="RequiredFieldValidator4" runat="server" ControlToValidate="tbxMajorTreatment" ErrorMessage="[TREATMENT] - Major Treatment Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                            </tr>
                            <tr><td colspan="6">&nbsp;</td></tr>
                            <tr>
                                <td class="auto-style3">Condition After Adjustment:</td>
                                <td colspan="5" class="auto-style3">
                                    <asp:TextBox ID="tbxConditionAfterAdj" runat="server" CssClass="tbxform" Width="100px" ValidationGroup="vgFormMain"></asp:TextBox>  
                                    <asp:RequiredFieldValidator ID="rfvSituation9" runat="server" ControlToValidate="tbxConditionAfterAdj" ErrorMessage="[TREATMENT] - Condition After Adjustment Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <asp:TextBox ID="tbxConditionAfterAdjMin" runat="server" CssClass="tbxform" Width="50px" ValidationGroup="vgFormMain"></asp:TextBox> 
                                    <asp:RequiredFieldValidator ID="rfvSituation10" runat="server" ControlToValidate="tbxConditionAfterAdjMin" ErrorMessage="[TREATMENT] - Condition After Adjustment Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    / 
                                    <asp:TextBox ID="tbxConditionAfterAdjMax" runat="server" CssClass="tbxform" Width="50px" ValidationGroup="vgFormMain"></asp:TextBox> 
                                    <asp:RequiredFieldValidator ID="rfvSituation11" runat="server" ControlToValidate="tbxConditionAfterAdjMax" ErrorMessage="[TREATMENT] - Condition After Adjustment Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                </td>
                            </tr>
                           
                            <tr><td colspan="6">&nbsp;</td></tr>
                        </table>
                        <table style="border-spacing: 2px">
                            <tr><td colspan="5"><strong>Specify the value of condition before & after the adjustment</strong></td></tr>
                            <tr>
                                <td colspan="2" style="align-content:center">BEFORE ADJUSTMENT</td><td>&nbsp;</td><td colspan="2" style="align-content:center">AFTER ADJUSTMENT</td>
                            </tr>
                            <tr>
                                <td>Item</td><td>Value</td><td>&nbsp;</td><td>Value</td>
                            </tr>
                            <tr>
                                <td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjItem1"/></td><td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjValue1"/></td><td>&nbsp;<asp:TextBox runat="server" ID="tbxConBeforeAfterAdjItem4" Visible="false"/></td><td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjValue4"/></td>
                            </tr>
                            <tr>
                                <td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjItem2"/></td><td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjValue2"/></td><td>&nbsp;<asp:TextBox runat="server" ID="tbxConBeforeAfterAdjItem5" Visible="false"/></td><td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjValue5"/></td>
                            </tr>
                            <tr>
                                <td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjItem3"/></td><td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjValue3"/></td><td>&nbsp;<asp:TextBox runat="server" ID="tbxConBeforeAfterAdjItem6" Visible="false"/></td><td><asp:TextBox runat="server" ID="tbxConBeforeAfterAdjValue6"/></td>
                            </tr>
                        </table>
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel3" ID="tpReplacedParts" Visible="false">
            <headertemplate>REPLACED PARTS</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlReplacedParts" runat="server">
                    <div>
                        <table style="width: 100%">
                        <tr>
                            <td class="css-header">Changed Parts Confirmation</td>
                        </tr>
                        <tr>
                            <td style="vertical-align:top" class="auto-style5">
                                <table style="width:100%;padding: 1px 1px 1px 1px">
                                    <tr>
                                        <td>
                                            <%if (Me.hfBMTemplate.Value = "FL-Singulation / CSP Process (PM)") Then%>
                                            <table class="css-table-01">
                                                <tr>
                                                    <td>INSPECTION ITEM</td>
                                                    <td >USED</td>
                                                    <td >REPLACED</td>
                                                </tr>
                                                <tr>
                                                    <td>Flange</td>
                                                    <td><asp:DropDownList ID="ddlFlangeUsed" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                        <asp:ListItem Value="0">Select</asp:ListItem>
                                                        <asp:ListItem Value="A">A</asp:ListItem>
                                                        <asp:ListItem Value="B">B</asp:ListItem>
                                                        <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlFlangeReplaced" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Collet / Adhere Pad</td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlColletAdherePadUsed" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                        
                                                    </td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlColletAdherePadReplaced" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                        
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>Chuck Table / Jig Table</td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlChuckTJigTUsed" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlChuckTJigTReplaced" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                            </table>
                                            <%elseIf (Me.hfBMTemplate.Value = "FL / ATC Process (PM)") Then%>
                                            <table class="css-table-01">
                                                <tr>
                                                    <td>INSPECTION ITEM</td>
                                                    <td >USED</td>
                                                    <td >REPLACED</td>
                                                </tr>
                                                <tr>
                                                    <td>IC SOCKET</td>
                                                    <td><asp:DropDownList ID="ddlCPDataUsed1" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                        <asp:ListItem Value="0">Select</asp:ListItem>
                                                        <asp:ListItem Value="A">A</asp:ListItem>
                                                        <asp:ListItem Value="B">B</asp:ListItem>
                                                        <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlCPDataReplaced1" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem Value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>LEAD CLAMPER</td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlCPDataUsed2" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                        
                                                    </td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlCPDataReplaced2" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                        
                                                    </td>
                                                </tr>
                                                <tr>
                                                    <td>VACUUM PAD/COLLET</td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlCPDataUsed3" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                    <td>
                                                        <asp:DropDownList ID="ddlCPDataReplaced3" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                            <asp:ListItem Value="0">Select</asp:ListItem>
                                                            <asp:ListItem value="A">A</asp:ListItem>
                                                            <asp:ListItem Value="B">B</asp:ListItem>
                                                            <asp:ListItem Value="C">C</asp:ListItem>
                                                        </asp:DropDownList>
                                                    </td>
                                                </tr>
                                            </table>
                                            <% End If %>
                                        </td>
                                        <td style="vertical-align:top">
                                            &nbsp;</td>
                                    </tr>
                                </table>
                                
                            </td>
                        </tr>
                        <tr>
                            <td class="auto-style3">
                                </td>
                        </tr>
                        <tr>
                            <td>
                                &nbsp;</td>
                        </tr>
                        <tr>
                            <td class="css-header">CHANGED PARTS </td>
                        </tr>
                        <tr>
                            <td style="width:100%">
                                <table class="css-table">
                                    <tr>
                                        <td style="width:15%">ITEM NAME</td>
                                        <td  style="width:40%">TYPE</td>
                                        <td  style="width:5%">QTY</td>
                                        <td  style="width:10%">PARTS REPLACED</td>
                                        <td  style="width:10%">DATE</td>
                                        <td  style="width:10%">REMARKS/LIFE</td>
                                        <td  style="width:10%">PARTS INSTALLED</td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender1" runat="server" TargetControlID="tbxChangePartsQty1" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender1" /><asp:TextBox ID="tbxChangePartsQty1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsNewReworked1" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                        
                                        <td><asp:TextBox ID="tbxChangePartsDate1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" onkeydown="return false;" AutoPostBack="True"></asp:TextBox><ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxChangePartsDate1" BehaviorID="_content_CalendarExtender2" /></td>
                                        <td><asp:TextBox ID="tbxChangePartsMonths1" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" ReadOnly="False"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsInsNewReworked1" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender2" runat="server" TargetControlID="tbxChangePartsQty2" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender2" /><asp:TextBox ID="tbxChangePartsQty2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsNewReworked2" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                        
                                        <td><asp:TextBox ID="tbxChangePartsDate2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" onkeydown="return false;" AutoPostBack="True"></asp:TextBox><ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxChangePartsDate2" BehaviorID="_content_CalendarExtender1" /></td>
                                        <td><asp:TextBox ID="tbxChangePartsMonths2" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" ReadOnly="False"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsInsNewReworked2" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender3" runat="server" TargetControlID="tbxChangePartsQty3" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender3" /><asp:TextBox ID="tbxChangePartsQty3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsNewReworked3" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                        
                                        <td><asp:TextBox ID="tbxChangePartsDate3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" onkeydown="return false;" AutoPostBack="True"></asp:TextBox><ajaxToolkit:CalendarExtender ID="CalendarExtender3" runat="server" TargetControlID="tbxChangePartsDate3" BehaviorID="_content_CalendarExtender3" /></td>
                                        <td><asp:TextBox ID="tbxChangePartsMonths3" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" ReadOnly="False"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsInsNewReworked3" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName4" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType4" runat="server" CssClass="css-input90" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender4" runat="server" TargetControlID="tbxChangePartsQty4" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender4" /><asp:TextBox ID="tbxChangePartsQty4" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsNewReworked4" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                        
                                        <td><asp:TextBox ID="tbxChangePartsDate4" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" onkeydown="return false;" AutoPostBack="True"></asp:TextBox><ajaxToolkit:CalendarExtender ID="CalendarExtender4" runat="server" TargetControlID="tbxChangePartsDate4" BehaviorID="_content_CalendarExtender4" /></td>
                                        <td><asp:TextBox ID="tbxChangePartsMonths4" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" ReadOnly="False"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsInsNewReworked4" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox ID="tbxChangePartsName5" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td><asp:TextBox ID="tbxChangePartsType5" runat="server" CssClass="css-input90" MaxLength="500"></asp:TextBox></td>
                                        <td><ajaxToolkit:FilteredTextBoxExtender ID="FilteredTextBoxExtender5" runat="server" TargetControlID="tbxChangePartsQty5" ValidChars=" " FilterType="Numbers" BehaviorID="_content_FilteredTextBoxExtender5" /><asp:TextBox ID="tbxChangePartsQty5" runat="server" CssClass="css-input90"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsNewReworked5" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
                                        </td>
                                        
                                        <td><asp:TextBox ID="tbxChangePartsDate5" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain" onkeydown="return false;" AutoPostBack="True"></asp:TextBox><ajaxToolkit:CalendarExtender ID="CalendarExtender5" runat="server" TargetControlID="tbxChangePartsDate5" BehaviorID="_content_CalendarExtender5" /></td>
                                        <td><asp:TextBox ID="tbxChangePartsMonths5" runat="server" CssClass="css-input90" ValidationGroup="vgFormMain"  ReadOnly="False"></asp:TextBox></td>
                                        <td>
                                            <asp:RadioButtonList ID="rblChangePartsInsNewReworked5" runat="server" RepeatDirection="Horizontal" style="width:100%">
                                                <asp:ListItem Value="NEW">N</asp:ListItem>
                                                <asp:ListItem Value="REWORKED">R</asp:ListItem>
                                            </asp:RadioButtonList>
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
                                <table>
                                    <tr>
                                        <td><strong>Is the Package / Device Fixed?</strong> <br/>(If "Yes, neglect next question. If"No", review next question</td>
                                        <td>
                                            <asp:DropDownList runat="server" ID="ddlPkgDevFixed">
                                                <asp:ListItem Value="0">Select</asp:ListItem>
                                                <asp:ListItem Value="YES">YES</asp:ListItem>
                                                <asp:ListItem Value="NO">NO</asp:ListItem>
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr><td>&nbsp;</td></tr>
                                    <tr>
                                        <td><strong>Is the parts replaced common to other Packages / Devices?</strong> <br/>(If "Yes, review next question. If"No", neglect next question</td>
                                        <td>
                                            <asp:DropDownList runat="server" ID="ddlPartsRepCommon">
                                                <asp:ListItem Value="0">Select</asp:ListItem>
                                                <asp:ListItem Value="YES">YES</asp:ListItem>
                                                <asp:ListItem Value="NO">NO</asp:ListItem>
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr><td>&nbsp;</td></tr>
                                    <tr>
                                        <td><strong>Is the setting STD common to other Packages / Devices?</strong> <br/>(If "Yes, review next question. If"No", neglect next question</td>
                                        <td>
                                            <asp:DropDownList runat="server" ID="ddlSetSTDCommon">
                                                <asp:ListItem Value="0">Select</asp:ListItem>
                                                <asp:ListItem Value="YES">YES</asp:ListItem>
                                                <asp:ListItem Value="NO">NO</asp:ListItem>
                                            </asp:DropDownList>
                                        </td>
                                    </tr>
                                    <tr><td>&nbsp;</td></tr>
                                </table>
                            </td>
                            </tr>

                            <tr>
                            <td>&nbsp;</td>
                            </tr>
                            
                            <tr>
                           
                                <td><strong>What are those packages / devices?</strong></td>
                            </tr>
                           <tr>
                            <td>
                                <table>
                                    <tr>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev1A"></asp:TextBox></td>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev1B"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev2A"></asp:TextBox></td>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev2B"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev3A"></asp:TextBox></td>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev3B"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev4A"></asp:TextBox></td>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev4B"></asp:TextBox></td>
                                    </tr>
                                    <tr>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev5A"></asp:TextBox></td>
                                        <td><asp:TextBox runat="server" ID="tbxPKGDev5B"></asp:TextBox></td>
                                    </tr>
                                    <tr><td>&nbsp;</td></tr>

                                </table>
                            </td>
                        </tr>
                    </table>
                   
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpQualityConfirmation" Visible="false">
            <headertemplate>QUALITY</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlQualityConfirmation" runat="server">
                    <div>
                         <table class="tbfont" style="width:100%">
                            <tr>
                                <td class="css-header">QUALITY CONFIRMATION</td>
                            </tr>
                             <tr>
                                 <td>
                                     <table>
                                         <tr>
                                             <td style="width:50%">
                                                 <table class="css-table">
                                                     <tr>
                                                         <td style="width:70%">LOT NO. Requested for Inspection</td>
                                                         <td style="width:30%"><asp:TextBox ID="tbxLotNoReqForInsp" runat="server" CssClass="css-input80"  ValidationGroup="vgFormMain"></asp:TextBox></td>
                                                     </tr>
                                                 </table>
                                             </td>
                                             <td style="width:50%">
                                                 <table class="css-table">
                                                     <tr>
                                                         <td style="width:70%">Device for Inspection</td>
                                                         <td style="width:30%"><asp:TextBox ID="tbxDeviceforInspection" runat="server" CssClass="css-input80" ValidationGroup="vgFormMain"></asp:TextBox></td>
                                                     </tr>
                                                 </table>
                                             </td>
                                         </tr>
                                     </table>
                                 </td>
                             </tr>
                             <tr>
                                 <td>
                                     <%if Me.hfBMTemplate.Value = "FL-Singulation / CSP Process (PM)" Then%>
                                     <table class="css-table-01">
                                         <tr>
                                             <td colspan="2">INSPECTION ITEM</td>
                                             <td>BEFORE</td>
                                             <td>AFTER</td>
                                             <td>QUALITY</td>
                                             <td colspan="2">INSPECTION ITEM</td>
                                             <td>BEFORE</td>
                                             <td>AFTER</td>
                                             <td>QUALITY&nbsp;</td>
                                         </tr>
                                         <tr>
                                             <td rowspan="3">Marking</td>
                                             <td class="auto-style3">No Mark / Inverted Marking
                                                 </td>
                                             <td class="auto-style3">
                                                <asp:DropDownList ID="ddlNoMarkIvertedMarkingBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                <asp:DropDownList ID="ddlNoMarkIvertedMarkingAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                 <asp:DropDownList ID="ddlNoMarkIvertedMarkingQuality" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td rowspan="2">Picker</td>
                                             <td class="auto-style3">IC Mispossition
                                                 </td>
                                             <td class="auto-style3">
                                                <asp:DropDownList ID="ddlICMispossitionBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                 <asp:DropDownList ID="ddlICMispossitionAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                 <asp:DropDownList ID="ddlICMispossitionQuality" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Misplaced / Double Marking
                                                 
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlMisplacedDoubleMarkingBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlMisplacedDoubleMarkingAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlMisplacedDoubleMarkingQuality" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>IC Orientation
                                                 
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlICOrientationBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlICOrientationAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlICOrientationQuality" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>2Cut / Erased / Scratched Marking
                                                 
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddl2CutErasedScratchedMarkingBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                   <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddl2CutErasedScratchedMarkingAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddl2CutErasedScratchedMarkingQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td rowspan="2">UWD</td>
                                             <td>Water Stain
                                                 
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlWaterStainBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlWaterStainAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlWaterStainQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td rowspan="3">Dicer</td>
                                             <td>Chipping / Melted Plate
                                                 
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlChippingBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlChippingAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlChippingQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Damage Frame
                                                 
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlDamageFrameBefore" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlDamageFrameAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlDamageFrameQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Kerf Width / Misaligned Cutting
                                                 
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlKerfWidthBefore" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                   <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlKerfWidthAfter" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                   <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlKerfWidthQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td rowspan="5">Appearance</td>
                                             <td>Scratch on Leads / Heatsink
                                                 
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlScratchonLeadsHeatsinkBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlScratchonLeadsHeatsinkAfter" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlScratchonLeadsHeatsinkQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Lead / Side Cut Residue
                                                 </td>
                                             <td>
                                                <asp:DropDownList ID="ddlLoadSideCutResidueBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlLoadSideCutResidueAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlLoadSideCutResidueQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Package Crack
                                                 </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlPackageCrackBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlPackageCrackAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlPackageCrackQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td rowspan="3">Ball Placer</td>
                                             <td>Flux Bridging
                                                 </td>
                                             <td>
                                                <asp:DropDownList ID="ddlFluxBridgingBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlFluxBridgingAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlFluxBridgingQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Foreign Material / Ibutso
                                                 </td>
                                             <td>
                                                <asp:DropDownList ID="ddlForeignMatIbutsoBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlForeignMatIbutsoAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlForeignMatIbutsoQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Ball Bridging
                                                 </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlBallBridgingBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlBallBridgingAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlBallBridgingQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>X-Mark Mixed
                                                 </td>
                                             <td>
                                                <asp:DropDownList ID="ddlXMarkMixedBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlXMarkMixedAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlXMarkMixedQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Unmelted Ball
                                                 </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlUnmeltedBallBefore" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlUnmeltedBallAfter" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlUnmeltedBallQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>No Ball / Smashed Ball / Ball Sized
                                                 </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlNoBallSmashedBallSizedBefore" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlNoBallSmashedBallSizedAfter" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlNoBallSmashedBallSizedQuality" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                     </table>
                                     <%elseIf (Me.hfBMTemplate.Value = "FL / ATC Process (PM)") Then%>
                                     <table class="css-table-01">
                                         <tr>
                                             <td colspan="2">INSPECTION ITEM</td>
                                             <td>BEFORE</td>
                                             <td>AFTER</td>
                                             <td>QUALITY</td>
                                             <td colspan="2">INSPECTION ITEM</td>
                                             <td>BEFORE</td>
                                             <td>AFTER</td>
                                             <td>QUALITY&nbsp;</td>
                                         </tr>
                                         <tr>
                                             <td rowspan="3">Marking</td>
                                             <td class="auto-style3">No Mark / Inverted Marking
                                                 </td>
                                             <td class="auto-style3">
                                                <asp:DropDownList ID="ddlQCDataBefore1" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                <asp:DropDownList ID="ddlQCDataAfter1" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                 <asp:DropDownList ID="ddlQCDataQuality1" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td rowspan="4">Appearance</td>
                                             <td class="auto-style3">Bent / Float / Sink/Stress/Cut leads</td>
                                             <td class="auto-style3">
                                                <asp:DropDownList ID="ddlQCDataBefore10" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                 <asp:DropDownList ID="ddlQCDataAfter10" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td class="auto-style3">
                                                 <asp:DropDownList ID="ddlQCDataQuality10" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Misalign marking / Double marking</td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataBefore2" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter2" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality2" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Chip-off / Chip crack/Mold crack</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore11" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter11" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality11" runat="server" CssClass="css-combobox100"  Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Cut / Erased / Blurred marking</td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataBefore3" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validateOPQuality()">
                                                   <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter3" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality3" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Lead defect/ Lead cut residue</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore12" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter12" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"  Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality12" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateGLQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td rowspan="3">Test</td>
                                             <td>FL hige/ Plating Hige / Residue</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore4" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter4" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality4" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Damage Frame/Foreign matls./Ibutsu</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore13" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter13" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality13" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Abnormal yield - 2% and less</td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataBefore5" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                   <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter5" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                   <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality5" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td rowspan="5">Emboss / Cover</td>
                                             <td>Adhesive strength / Peel Test</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore14" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter14" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality14" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Teleco/ASI check
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataBefore6" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter6" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality6" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Cover Tape misposition/Damage /Scratch
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore15" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter15" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality15" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td rowspan="3">Tiebar</td>
                                             <td>Cut bari/residue</td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataBefore7" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter7" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality7" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Cover Tape Zure / Residue
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataBefore16" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter16" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality16" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Uncut tiebar/support</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore8" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter8" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality8" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Damage Emboss Tape</td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataBefore17" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                <asp:DropDownList ID="ddlQCDataAfter17" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality17" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                         <tr>
                                             <td>Tiebar misalignment</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore9" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter9" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality9" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>Inverted work /Hanuke</td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataBefore18" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" Enabled="False" onchange="validateOPQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataAfter18" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain" Enabled="False" onchange="validatePMQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="A">A</asp:ListItem>
                                                    <asp:ListItem Value="B">B</asp:ListItem>
                                                    <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                             <td>
                                                 <asp:DropDownList ID="ddlQCDataQuality18" runat="server" CssClass="css-combobox100" Enabled="False" ValidationGroup="vgFormMain" onchange="validateGLQuality()">
                                                     <asp:ListItem Value="0">Select</asp:ListItem>
                                                     <asp:ListItem Value="A">A</asp:ListItem>
                                                     <asp:ListItem Value="B">B</asp:ListItem>
                                                     <asp:ListItem Value="C">C</asp:ListItem>
                                                 </asp:DropDownList>
                                             </td>
                                         </tr>
                                     </table>
                                        
                                     <%End If %>
                                 </td>
                             </tr>
                             <tr>
                                 <td>
                                    
                                     <asp:CheckBox runat="server" ID="isNotQuality1" Text="[OP] - Not a Quality BM?" onchange="ValidateIsNotQuality1();" Enabled="False"/>
                                     <asp:TextBox runat="server" ID="isNotQualityFound" CssClass="css-nocolor"/>
                                   <%if (userData_Position.Text = "OP" Or userData_Position.Text = "GL" Or userData_Position.Text = "PM" Or userData_Position.Text = "PMI" Or userData_Position.Text = "PEI") Then%> 
                                     <asp:RequiredFieldValidator ID="rvisNotQualityFound" runat="server" ControlToValidate="isNotQualityFound" ErrorMessage="[QC] - No Selected Quality For this BM" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <%End If %>
                                 </td>
                             </tr>
                             <tr>
                                 <td>
                                     
                                     <asp:CheckBox runat="server" ID="isNotQuality2" Text="[PM] - Not a Quality BM?" onchange="ValidateIsNotQuality2();" Enabled="False"/>
                                     <asp:TextBox runat="server" ID="isNotQualityFound2" CssClass="css-nocolor"/>
                                    <%if (userData_Position.Text = "PM" Or userData_Position.Text = "PMI" Or userData_Position.Text = "PEI" Or userData_Position.Text = "PE") Then%> 
                                     <asp:RequiredFieldValidator ID="RequiredFieldValidator10" runat="server" ControlToValidate="isNotQualityFound2" ErrorMessage="[QC] - No Selected Quality For this BM" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <%End If %>
                                 </td>
                             </tr>
                             <tr>
                                 <td>
                                     
                                     <asp:CheckBox runat="server" ID="isNotQuality3" Text="[GL] - Not a Quality BM?" onchange="ValidateIsNotQuality3();" Enabled="False"/>
                                     <asp:TextBox runat="server" ID="isNotQualityFound3" CssClass="css-nocolor"/>
                                    <%if (userData_Position.Text = "GL" And lblBMStatusID.Text <> "0") Then%> 
                                     <asp:RequiredFieldValidator ID="RequiredFieldValidator11" runat="server" ControlToValidate="isNotQualityFound3" ErrorMessage="[QC] - No Selected Quality For this BM" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                    <%End If %>
                                 </td>
                             </tr>
                        </table>
                    
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat = "server" HeaderText="TabPanel6" ID="tpSummary" Visible="false">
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
                                             <td Class="css-td30percent">Current PM In-Charge of Request:&nbsp;&nbsp;&nbsp; </td>
                            <td Class="css-td30percent">
                                <asp:TextBox ID = "tbxCurrentPM" runat="server" CssClass="css-input100" onkeydown="return false;"></asp:TextBox></td>
                            <td Class="css-td50percent">&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td> PM Category:<asp:RequiredFieldValidator ID = "RequiredFieldValidator58" runat="server" ControlToValidate="ddlPMCategory" ErrorMessage="[Summary] - PM Category Field is Empty" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator> </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlPMCategory" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain">
                                </asp:DropDownList></td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td> BM Content:<asp:RequiredFieldValidator ID = "RequiredFieldValidator59" runat="server" ControlToValidate="ddlBMContentID" ErrorMessage="[SUMMARY] - No selected BM Content" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                                
                            </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlBMContentID" runat="server"  CssClass="css-combobox100" ValidationGroup="vgFormMain" AutoPostBack="true" OnSelectedIndexChanged="ddlBMContentID_SelectedIndexChanged"></asp:DropDownList>
                                &nbsp;<asp:CheckBox runat = "server" ID="cbQualityIssue" Enabled="false" Visible="false" Text="Production Quality Issue"/>
                            </td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td> BM Case:</td>
                            <td>
                                                         <asp:TextBox ID = "tbxBMCase" runat="server" CssClass="css-input100" Enabled="false"></asp:TextBox>
                            </td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                         <td> BM Unit:<asp:RequiredFieldValidator ID = "RequiredFieldValidator60" runat="server" ControlToValidate="ddlBMUnitID" ErrorMessage="[SUMMARY] - No Selected BM Unit" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlBMUnitID" runat="server" CssClass="css-combobox100"  ValidationGroup="vgFormMain"></asp:DropDownList></td>
                            <td></td>
                        </tr>
                        <tr>
                                                         <td> BM Point:<asp:RequiredFieldValidator ID = "RequiredFieldValidator61" runat="server" ControlToValidate="ddlBMPointID" ErrorMessage="[SUMMARY] - No Selected BM Point" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                         <asp:DropDownList ID = "ddlBMPointID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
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
                                <asp:TextBox runat="server" ID="tbxSummaryBMWhy" CssClass="css-input100" Enabled="false"></asp:TextBox> <asp:DropDownList ID = "ddlBMCauseID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Visible="false"></asp:DropDownList></td>
                            <td Class="auto-style6"></td>
                        </tr>
                        <tr>
                                                                     <td> Preventive Measure:<asp:RequiredFieldValidator ID = "RequiredFieldValidator64" runat="server" ControlToValidate="ddlPrevMeasureID" ErrorMessage="[SUMMARY] - No Selected Preventive Measure" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                                     <asp:DropDownList ID = "ddlPrevMeasureID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain"></asp:DropDownList></td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                                     <td>4M:<!--<asp:RequiredFieldValidator ID = "RequiredFieldValidator65" runat="server" ControlToValidate="ddlI4MID" ErrorMessage="[SUMMARY] - No Selected 4M" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>-->
                            </td>
                            <td>
                                                                     <asp:TextBox runat="server" ID="tbxSummaryBM4M" CssClass="css-input100" Enabled="false"></asp:TextBox> <asp:DropDownList ID = "ddlI4MID" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain" Visible="false"></asp:DropDownList></td>
                            <td></td>
                        </tr>
                        <tr>
                                                                     <td> PM Andon:&nbsp;&nbsp;&nbsp;&nbsp; </td>
                            <td>
                                                                     <asp:RadioButtonList ID = "rdbPMAndon" runat="server" RepeatDirection="Horizontal">
                                    <asp:ListItem Value="With">With</asp:ListItem>
                                    <asp:ListItem Value="Without" Selected = "True" > Without</asp:ListItem>
                                </asp:RadioButtonList></td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                            <td>INSPN Related BM:<%if (userData_Position.Text = "PM" Or userData_Position.Text = "PE") Then%><asp:RequiredFieldValidator ID="RequiredFieldValidator9" runat="server" ControlToValidate="ddlBMINSPN"  ErrorMessage="[SUMMARY] - No Selected INSPN Related BM" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End If%></td>
                            <td class="auto-style4">
                                <asp:DropDownList ID="ddlBMINSPN" runat="server" CssClass="css-combobox100">
                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                    <asp:ListItem Value="No">No</asp:ListItem>
                                </asp:DropDownList>
                            </td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                                     <td> Remarks : <asp:RequiredFieldValidator ID = "RequiredFieldValidator66" runat="server" ControlToValidate="ddlPMRemarks" ErrorMessage="[SUMMARY] - No Selected Remarks" ForeColor="Red" InitialValue="0" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator>
                            </td>
                            <td>
                                                                     <asp:DropDownList ID = "ddlPMRemarks" runat="server" CssClass="css-combobox100" ValidationGroup="vgFormMain">
                                    <asp:ListItem Value = "0" >Select</asp:ListItem>
                                    <asp:ListItem Value = "Pass" > Pass</asp:ListItem>
                                    <asp:ListItem Value = "Fail" > Fail</asp:ListItem>
                                    <asp:ListItem Value = "Fail->Pass" > Fail -> Pass</asp:ListItem>
                                </asp:DropDownList></td>
                            <td>&nbsp;</td>
                        </tr>
                        <tr>
                                                                     <td>&nbsp;</td>
                            <td>&nbsp;</td>
                            <td>&nbsp;</td>
                        </tr>
                    </table>
                    </div>
                </asp:Panel>
            </contenttemplate>
        </ajaxToolkit:TabPanel>

        <ajaxToolkit:TabPanel runat = "server" HeaderText="TabPanel5" ID="tpEvidenceMaking" Visible="false">
            <headertemplate> EVIDENCE MAKING</headertemplate>
            <contenttemplate>
                                                                     <asp:Panel ID = "pnlEvidenceMaking" runat="server">
                    <div style = "width:100%" >
                        <table class="css-table">
                            <tr>
                                <td class="css-header">Evidence Making<asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" ControlToValidate="BMEvidence_RCount" ErrorMessage="[EM] Incomplete Evidence Making" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                            </tr>
                            <tr>
                                <td>
                                    <table>
                                        <tr><td colspan="2"><asp:Panel ID="frmConfirmation" Visible="False" Runat="server"><asp:Label id="lblUploadResult" Runat="server"/></asp:Panel><asp:TextBox runat="server" ID="BMEvidence_RCount" BorderStyle="None" CssClass="css-nocolor"/></td></tr>
                                        <tr>
                                            <td>Title: </td><td><asp:TextBox ID="tbxBMEvidence_Title" runat="server" CssClass="css-input90"/></td>
                                        </tr>
                                        <tr>
                                            <td>Remarks: </td><td><asp:TextBox ID="tbxBMEvidence_Desc" runat="server" CssClass="css-input90"/></td>
                                        </tr>
                                        <tr>
                                            <td>Category: </td>
                                            <td>
                                                <asp:DropDownList ID="tbxBMEvidence_Category" runat="server" CssClass="css-input90">
                                                    <asp:ListItem Value="0">SELECT</asp:ListItem>
                                                    <asp:ListItem Value="PROBLEM POINT / PHENOMENON">PROBLEM POINT / PHENOMENON</asp:ListItem>
                                                    <asp:ListItem Value="ACTION TAKEN / EVIDENCE AFTER ADJUSTMENT">ACTION TAKEN / EVIDENCE AFTER ADJUSTMENT</asp:ListItem>
                                                    <asp:ListItem Value="BEFORE AND AFTER QUALITY CONFIRMATION">BEFORE AND AFTER QUALITY CONFIRMATION</asp:ListItem>
                                                </asp:DropDownList>

                                            </td>
                                        </tr>
                                        <tr>
                                            <td>Images: </td><td><asp:fileupload ID="oFile" runat="server"/>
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
                                                Troubleshooting Checksheet Confirmation
                                            </td>
                                        </tr>
                                        <tr>
                                            <td colspan="2">
                                                <table>
                                                    <tr>
                                                        <td>1. Part or item adjusted is included on EQCPT lot treatment guide?</td>
                                                        <td><asp:RadioButtonList runat="server" ID="rblBMEvidence_TCConfirm1" RepeatColumns="2"><asp:ListItem Value="Yes">Yes </asp:ListItem> <asp:ListItem Value="No" Selected="True">No</asp:ListItem></asp:RadioButtonList></td>
                                                    </tr>
                                                    <tr>
                                                        <td>2. Part or item adjusted is included on pass trouble lot treatment guide?</td>
                                                        <td><asp:RadioButtonList runat="server" ID="rblBMEvidence_TCConfirm2" RepeatColumns="2"><asp:ListItem Value="Yes">Yes </asp:ListItem> <asp:ListItem Value="No" Selected="True">No</asp:ListItem></asp:RadioButtonList></td>
                                                    </tr>
                                                    <tr>
                                                        <td>3. Can be use as reference in future?</td>
                                                        <td><asp:RadioButtonList runat="server" ID="rblBMEvidence_TCConfirm3" RepeatColumns="2"><asp:ListItem Value="Yes">Yes </asp:ListItem> <asp:ListItem Value="No" Selected="True">No</asp:ListItem></asp:RadioButtonList></td>
                                                    </tr>
                                                </table>
                                                            
                                            </td>
                                        </tr>
                                        
                                        <tr>
                                            <td colspan="2">
                                                <asp:Button runat="server" Text="Upload" id="btnUpload" onclientclick="return validateEMaking();"/>
                                                <asp:Button runat="server" Text="Update" id="btnUpdateEMaking" Enabled="false" OnClientClick="return validateEMakingUpdate();"/>
                                                <asp:Button runat="server" Text="Print to PDF" id="btnEMPrintPDF"/>
                                                <asp:Button runat="server" Text="Print to Excel" id="btnEMPrintExcell" OnClick="btnEMPrintExcell_Click"/>
                                            </td>
                                        </tr>
                                    </table>

                                </td>
                            </tr>
                            <tr>
                                <td>
                                    <div style="text-align: left">
                                        <asp:Panel ID="Panel5" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center">
                                            <div style="text-align: left">
                                                <asp:GridView ID="GridView2" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="BMEvidenceID" Style="margin-right: 0px" OnRowDeleting="PendingRecordsGridview2_RowDeleting" OnRowCommand="GridView2_RowCommand"  PageSize="30">
                                                    <Columns>
                                                        <asp:TemplateField ShowHeader="False">
                                                            <ItemTemplate>
                                                                <asp:LinkButton ID="LinkButton2" runat="server" CommandName="Select" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>'>EDIT </asp:LinkButton>
                                                            <asp:Label runat="server" Text=" | "></asp:Label>
                                                            <asp:LinkButton ID="LinkButton1" runat="server" CommandName="Delete" DataTextField="BMEvidenceID" CommandArgument='<%# Eval("BMEvidenceID") %>' OnClientClick="return confirm('Are you sure you want to Delete this entry?');">DELETE </asp:LinkButton>                              
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:BoundField DataField="BMEvidence_Title" HeaderText="TITLE">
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
                                                    <asp:BoundField DataField="BMEvidence_DateTime" HeaderText="DATE/TIME">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    <asp:BoundField DataField="BMEvidence_UploadedBy" HeaderText="UPLOADED BY">
                                                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                                                    </asp:BoundField>
                                                    
                                                    
                                                    <asp:ImageField DataImageUrlField="BMEvidence_ImgFile" HeaderText="Image">
                                                        <ControlStyle Height="64px" Width="64px" />
                                                        <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                                                        <ItemStyle HorizontalAlign="Center" Wrap="False"/>
                                                    </asp:ImageField>
                                                    
                                                    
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

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpOcap" Visible="false">
            <headertemplate>OCAP</headertemplate>
            <contenttemplate>
                <asp:Panel ID="pnlOCap" runat="server">
                    <div>
                        <table>
                            <tr>
                                <td class="css-header">OCAP</td>
                            </tr>
                            <tr>
                                <td>
                                    &nbsp;
                                </td>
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
                                                                <asp:ListItem Value="NORMAL">NORMAL</asp:ListItem>
                                                                <asp:ListItem Value="ABNORMAL">ABNORMAL</asp:ListItem>
                                                                <asp:ListItem Value="TREATED">TREATED</asp:ListItem>
                                                            </asp:DropDownList>  
                                                            <%if (userData_Position.Text = "OP") Then%><asp:RequiredFieldValidator ID="rfvOCAPResult" runat="server" ControlToValidate="ddlOCAPResult"  ErrorMessage="[OCAP] - No Selected Judgement" ForeColor="Red" InitialValue="0" SetFocusOnError="True">*</asp:RequiredFieldValidator><%End If%>
                                                        </ItemTemplate>
                                                    </asp:TemplateField>
                                                    <asp:TemplateField HeaderText="REMARKS">
                                                        <ItemStyle Wrap="False" />
                                                        <ItemTemplate>
                                                            <asp:TextBox ID="tbxOCAPRemarks" runat="server" CssClass="css-input100" />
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

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpTSC" Visible="false">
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

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpMachineMaintenanceHistory" Visible="false">
            <headertemplate>Maintenance History</headertemplate>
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

        <ajaxToolkit:TabPanel runat="server" HeaderText="TabPanel5" ID="tpAccreditors" Visible="false">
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
                                            <td><strong>Package:</strong></td>
                                            <td><asp:Label ID="lblPkgName" runat="server"></asp:Label></td>
                                        </tr>
                                        <tr>
                                            <td><strong>Machine TYpe:</strong></td>
                                            <td><asp:Label ID="lblMCType" runat="server"></asp:Label></td>
                                            <td><strong>Lot Number:</strong></td>
                                            <td><asp:Label ID="lblLOTNo" runat="server"></asp:Label></td>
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
                                            <td><asp:TextBox runat="server" ID="tbxAccreditorI4MID" CssClass="css-input100" Enabled="false"></asp:TextBox>
                                                <asp:DropDownList ID="ddlAccreditorI4MID" runat="server"  ValidationGroup="vgFormMain" Visible="false">
                                                    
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
                                            <td>PM Reply:<% if userData_Position.Text = "PM" Then %><asp:RequiredFieldValidator ID="RequiredFieldValidator77" runat="server" ControlToValidate="tbxAccreditorPMReply"  ErrorMessage="[ACCREDITORS] - PM Remarks Field is Empty" ForeColor="Red" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator><% End if %></td>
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
                                            <td class="css-td60percent">PM</td>
                                        </tr>
                                        <tr>
                                            <td>Category:<asp:RequiredFieldValidator ID="RequiredFieldValidator67" runat="server" ControlToValidate="ddlAcceditorBMCategory"  ErrorMessage="[ACCREDITORS] - No Selected Category" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAcceditorBMCategory" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">

                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxAccreditorBMCategory" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>BM Content:<asp:RequiredFieldValidator ID="RequiredFieldValidator68" runat="server" ControlToValidate="ddlAccBMContentID"  ErrorMessage="[ACCREDITORS] - No Selected BM Content" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAccBMContentID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain" AutoPostBack="true" OnSelectedIndexChanged="ddlAccBMContentID_SelectedIndexChanged">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxAccBMContentID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>Case:<asp:RequiredFieldValidator ID="RequiredFieldValidator69" runat="server" ControlToValidate="ddlAccRequestItem"  ErrorMessage="[ACCREDITORS] - No Selected Case" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAccRequestItem" runat="server" CssClass="form-control input-sm css-input80" ValidationGroup="vgFormMain">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxAccRequestItem" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>M/C Unit:<asp:RequiredFieldValidator ID="RequiredFieldValidator70" runat="server" ControlToValidate="ddlACCBMUnitID"  ErrorMessage="[ACCREDITORS] - No Selected M/C Unit" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlACCBMUnitID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                    
                                                </asp:DropDownList>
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
                                            <td>Position:<asp:RequiredFieldValidator ID="RequiredFieldValidator71" runat="server" ControlToValidate="ddlBMACCPointID"  ErrorMessage="[ACCREDITORS] - No Selected Position" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCPointID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                   
                                                </asp:DropDownList>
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
                                            <td>Cause:<asp:RequiredFieldValidator ID="RequiredFieldValidator73" runat="server" ControlToValidate="ddlBMACCCauseID"  ErrorMessage="[ACCREDITORS] - No Selected Cause" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlBMACCCauseID" runat="server" CssClass="css-combobox80"  ValidationGroup="vgFormMain" AutoPostBack="true" OnSelectedIndexChanged="ddlBMACCCauseID_SelectedIndexChanged">
                                                    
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
                                            <td>Re-Occur:<asp:RequiredFieldValidator ID="RequiredFieldValidator74" runat="server" ControlToValidate="ddlACCPrevMeasureID"  ErrorMessage="[ACCREDITORS] - No Selected Re-Occur" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlACCPrevMeasureID" runat="server" CssClass="css-combobox80" ValidationGroup="vgFormMain">
                                                    
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxACCPrevMeasureID" runat="server" CssClass="css-input80" Enabled="False"/></td>
                                        </tr>
                                        <tr>
                                            <td>INSPN Related BM:<asp:RequiredFieldValidator ID="RequiredFieldValidator5" runat="server" ControlToValidate="ddlAcredINSPN"  ErrorMessage="[ACCREDITORS] - No Selected INSPN Related BM" ForeColor="Red" InitialValue="0" SetFocusOnError="True"  ValidationGroup="vgFormMain">*</asp:RequiredFieldValidator></td>
                                            <td class="auto-style4">
                                                <asp:DropDownList ID="ddlAcredINSPN" runat="server" CssClass="css-combobox80">
                                                    <asp:ListItem Value="0">Select</asp:ListItem>
                                                    <asp:ListItem Value="Yes">Yes</asp:ListItem>
                                                    <asp:ListItem Value="No">No</asp:ListItem>
                                                </asp:DropDownList>
                                            </td>
                                            <td><asp:TextBox ID="tbxACCbmID" runat="server" CssClass="css-input80"  Enabled="False" Visible="false"/><asp:TextBox ID="tbxAcredINSPN" runat="server" CssClass="css-input80"  Enabled="False"/></td>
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
                        <asp:Label runat="server" ID="lblGLInvalidReason" Text="Reason: "></asp:Label> <asp:RequiredFieldValidator ID="RequiredFieldValidator78" runat="server" ControlToValidate="tbxGLInvalidReason" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalGLtoPM">*</asp:RequiredFieldValidator>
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

    <div style="text-align: center">
        <br/>
        <asp:Button ID="cbtnPMConfirmPEDone" runat="server" Text="Approve" Width="205" Visible="False" />
        <asp:Button ID="cbtnPEApprovePMTurnover" runat="server" Text="Approve" Width="205" Visible="False"/>
        <asp:Button ID="cbtnGLResolvedOPReq" runat="server" Text="RESOLVED" Width="205" onclientclick="return askConfirm('You are about to confirm this request as Resolved, do you want to continue?');" Visible="False" ValidationGroup="vgFormMain"/>
        <asp:Button ID="cbtnGLApproveOPReq" runat="server" Text="PROCEED" Width="205" onclientclick="return validateGLProceed();" Visible="False" ValidationGroup="vgFormMain"/>
        <asp:Button ID="btnGLInvalidOPReq" runat="server" CssClass="roundCorner" Text="INVALID REQUEST" Width="205" Visible="False" CausesValidation="False"/>
        <asp:Button ID="cbtnPMApproveGLOPReq" runat="server" Text="APPROVE" Width="205" onclientclick="return validateIsHandlingBM();" Visible="False" />
        <asp:Button ID="cbtnPMApproveGLOPReq_Invalid" runat="server" Text="INVALID REQUEST" Width="205" Visible="False" CausesValidation="false"/>
        <asp:Button ID="btnPMSaveData" runat="server" CssClass="roundCorner" Text="SAVE BM DETAILS" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to save this BM Data, do you want to continue?')"/>
        <asp:Button ID="btnPMEndRepair" runat="server" CssClass="roundCorner" Text="END REPAIR" Width="205px" Visible="False" onclientclick="return Validate();"/>
        <asp:Button ID="btnPMTurnovertoPE" runat="server" CssClass="roundCorner" Text="TURNOVER TO PE" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to turnover this request to PE, do you want to continue?')"/>
        <asp:Button ID="btnGLConf" runat="server" CssClass="roundCorner" Text="For GL Confirmation" Width="205px" Visible="False" OnClientClick="return Validate();" ValidateRequestMode="Enabled" />
        <asp:Button ID="btnGLConfirmPMDone" runat="server" CssClass="roundCorner" Text="Confirmed PM Done" Width="205px" Visible="False" OnClientClick="return Validate();"/>
        <asp:Button ID="btnGLReturntoPM" runat="server" CssClass="roundCorner" Text="Return to PM" Width="205px" Visible="False" onclientclick="return askConfirm('You are about to return this request, do you want to continue?')"/>
        <% If userData_Position.Text = "PMI" And (lblTurnover.Text = "CC" Or lblTurnover.Text = "VIS" Or lblTurnover.Text = "PE") Then %>

        <%End If%>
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
        <asp:Button ID="btnEndMonitoring" runat="server" CssClass="roundCorner" Text="End Monitoring" Width="161px" Visible="False" />
        <asp:Button ID="btnConfirmRestart" runat="server" CssClass="roundCorner" Text="Confirm/Restart" Width="161px" Visible="False" />
        <asp:Button ID="btnReturnToPM" runat="server" CssClass="roundCorner" Text="Return to PM" Width="161px" Visible="False" />
        <asp:Button ID="btnForICApproval" runat="server" CssClass="roundCorner" Text="For In-Charge Approval" Width="241px" Visible="False" />
        <asp:Button ID="btnApprove" runat="server" CssClass="roundCorner" Text="Approve" Width="132px" Visible="False" />
        <asp:Button ID="btnSave" runat="server" CssClass="roundCorner" Text="Save" Width="132px" Visible="False" />
        <asp:Button ID="btnTurnover" runat="server" CssClass="roundCorner" Text="Turnover" Width="132px" Visible="False" />
        <% If CInt(lblBMStatusID.Text) >= 4 Then %>
        <asp:Button ID="btnPrintPDF" runat="server" CssClass="roundCorner" Text="Print BM as PDF" Width="164px" Visible="False" CausesValidation="False" />
        <asp:Button ID="btnPrintExcel" runat="server" CssClass="roundCorner" Text="Print BM as Excel" Width="164px" Visible="False" CausesValidation="False" OnClick="btnPrintExcel_Click"/>        
        <asp:Button ID="btnPrintEMPDF" runat="server" CssClass="roundCorner" Text="Print Evidence as PDF" Width="164px" Visible="False" CausesValidation="False" OnClick="btnPrintEMPDF_Click"/>
        <asp:Button ID="btnPrintEMExcel" runat="server" CssClass="roundCorner" Text="Print Evidence as Excel" Width="164px" Visible="False" CausesValidation="False" OnClick="btnPrintEMExcel_Click"/>
        <% End If %>
        <asp:Button ID="btnAccRetPM" runat="server" CssClass="roundcorner" Text="Return to PM" Width="164px" Visible="False" OnClientClick="return Validate();" CausesValidation="False"/>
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

</asp:Content>
