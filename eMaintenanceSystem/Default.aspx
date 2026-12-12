<%@ Page Title="Home Page" Language="VB" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Default.aspx.vb" Inherits="eMaintenanceSystem._Default" %>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server" DefaultButton="HiddenButton">


    <div>
        <div><br></div>
        <div style="border:1px solid #ccc;">
            <table style="width:100%;padding: 5px 5px 5px 5px;">
                <tr><td colspan="8" style="height:24px"><strong>BM STATUS STATISTICS</strong></td></tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="lblStatus1" Text="GL APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal1" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="lblStatus2" Text="ACCREDITOR APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal2" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label1" Text="RETURN TO EE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal3" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label2" Text="PM WAITING" OnClick="lblStatus1_Click" /></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal4" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label3" Text="RETURN TO PM" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal5" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label4" Text="BM CLOSED" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal6" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label5" Text="ON GOING ADJUSTMENT" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal7" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label11" Text="EE TURNOVER APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal8" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label14" Text="OCAP BM RESOLVED" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal9" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label6" Text="ON GOING EE REPAIR" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal10" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label10" Text="PM TURNOVER APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal11" Text="0" /><td>&nbsp;</td></td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label13" Text="VOID BM REQUEST" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal12" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label7" Text="PM REPAIR DONE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal13" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label9" Text="ACCREDITOR RETURN TO PM" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal14" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label12" Text="INVALID REQUEST" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal15" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label8" Text="EE REPAIR DONE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal16" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="LinkButton1" Text="PM RETURNED TO ACCREDITOR" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal17" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"></td><td style="background-color:lightblue;width:8.33%">&nbsp;</td>
                </tr>
            </table>
        </div>
        
        <div>
            <asp:Timer ID="tmrRefrehData" runat="server" OnTick="tmrRefrehData_Tick" Interval="300000"></asp:Timer>
        </div>
        <br />
        <div style="align-content:center;width:100%; align-items:center">
            <table>
                <tr>
                    <td style="height:32px; background-color:#CEB303; color:white; font-weight:800; text-align:center;">
                        &nbsp;GL REMAINING APPROVAL: <asp:Label runat="server" ID="lblGLTotal" Text="0" CssClass=""/> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <td style="height:32px; background-color:red; color:white; font-weight:800; text-align:center;">
                        &nbsp;PM REMAINING APPROVAL: <asp:Label runat="server" ID="lblPMTotal" Text="0" /> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <td  style="height:32px; background-color:green; color:white; font-weight:800; text-align:center;">
                        &nbsp;EE REMAINING APPROVAL: <asp:Label runat="server" ID="lblEETotal" Text="0"/> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <td  style="height:32px; background-color:orange; color:white; font-weight:800; text-align:center;">
                        &nbsp;GL BM (REPAIR DONE) CONFIRMATION: <asp:Label runat="server" ID="lblGLCTotal" Text="0"/> &nbsp;
                    </td>
                    <td>&nbsp;<asp:HiddenField runat="server" Value="0" id="initSqlSearchCrit"/></td>
                    <td>&nbsp;<asp:HiddenField runat="server" Value="" id="hfSearchCrit"/></td>
                </tr>
            </table>
        </div>    
        <br/>
        <style type="text/css">
            
            @keyframes blinking {
            0%{
                  color: #ff3d50;
                }
                /* YOU CAN ADD MORE COLORS IN THE KEYFRAMES IF YOU WANT
                50%{
                  color: #55d66b;
                }
                */
                100%{
                  color: #222291;
                }
              }
            #lblEETotal{
                font-size: 1.3em;
                font-weight: bold;
                /* NAME | TIME | ITERATION */
                animation: blinking 1s infinite;
              }
            input[type=”text”] { 
                max-width: 1000px;   
            }
            .css-input10 {
                padding: 1px;
                border: thin solid #ccc;
                width: 10%
                ani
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
                width: 80%
            }

            .css-input90 {
                padding: 1px;
                border: thin solid #ccc;
                width: 90%
            }

            .css-input100 {
                padding: 1px;
                border: thin solid #ccc;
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
                width: 80%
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

            .css-table {
                font-family: Verdana, Geneva, Tahoma, sans-serif;
                font-size: small;
                width: 100%;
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
        
        </style>

        <script>
                CallBlink('<%= lblGLTotal.ClientID %>');
                function Blink(controlId) {
                        var control = document.getElementById(controlId);
                        if (!control) return;
                        control.style.backgroundColor = control.style.backgroundColor === 'red' ? 'blue' : 'red';
                }
 
                function CallBlink(controlId) {
                        setInterval(function() { Blink(controlId); }, 500);
                }
             
        </script>
   <asp:Panel ID="Panel1" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center" DefaultButton="HiddenButton">
        <div>

        </div>
        <div style="width:100%; text-align:right; margin-bottom:1px "><asp:Button ID="HiddenButton" style="display:none;" OnClientClick="return false;" runat="server" Text="Button"></asp:Button>
            
            Process: <asp:DropDownList ID="ddlProcID" runat="server" Visible="True" AutoPostBack="true" OnSelectedIndexChanged="ddlProcID_SelectedIndexChanged">
            </asp:DropDownList>&nbsp;
            LOCATION: <asp:DropDownList ID="ddlLocID" runat="server" Visible="True" AutoPostBack="true" OnSelectedIndexChanged="ddlLocID_SelectedIndexChanged">
            </asp:DropDownList>
            
    &nbsp;DATE FROM:<asp:TextBox runat="server" ID="tbxDateFrom" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateFrom_TextChanged"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxDateFrom" />
    &nbsp; TO
            <asp:TextBox ID="tbxDateTo" runat="server" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateTo_TextChanged"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxDateTo" />
    &nbsp; 
            BM STATUS:
            <asp:DropDownList ID="ddlProcessList" runat="server" CssClass="css-combobox10" AutoPostBack="True">
                
            </asp:DropDownList>
            &nbsp;<asp:Button ID="btnRefreshStats" runat="server" Text="Refresh" style="" OnClick="btnRefreshStats_Click"/>
        </div>
    
    
        <div style="text-align: left">
        <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="bmID" Style="margin-right: 0px" OnPageIndexChanging="GridView1_PageIndexChanging" PageSize="30">
            <Columns>
                <asp:BoundField DataField="Process" HeaderText="Process">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="Location" HeaderText="Location">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:CommandField ButtonType="Button" HeaderText="SELECT" ShowSelectButton="True" Visible="False">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                </asp:CommandField>
                <asp:BoundField DataField="PMCategory" HeaderText="PM CATEGORY">
                    <HeaderStyle Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="MCNo" HeaderText="MC No.">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="MCType" HeaderText="MCType">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                    <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="DeviceName" HeaderText="DEVICE NAME">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="LOTNo" HeaderText="LOT NO.">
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
                <asp:BoundField DataField="TimeOfRequest" HeaderText="TIME OF REQUEST">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="True" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed" HeaderText="ELAPSED TIME">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="BMStatus" HeaderText="BM STATUS">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqBy" HeaderText="GL CONFIRMED REQUEST BY">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqDate" HeaderText="GL CONFIRMED REQUEST BY">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed2" HeaderText="GL ELAPSED TIME">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqBy" HeaderText="PM CONFIRMED REQUEST BY">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqDate" HeaderText="PM CONFIRMED REQUEST DATE">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="StartOfRepair" HeaderText="START OF REPAIR">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="EndOfRepair" HeaderText="START OF REPAIR">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed3" HeaderText="REPAIR TIME">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="RepairedByEnd" HeaderText="REPAIRED BY">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                
            </Columns>
            <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
            <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
            <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
            <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
        </asp:GridView>
    </div>
    </asp:Panel>
    </div>
    
</asp:Content>
