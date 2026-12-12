<%@ Page Title="Home Page" Language="VB" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Default_TE.aspx.vb" Inherits="eMaintenanceSystem._Default_TE" %>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server" DefaultButton="HiddenButton">


    <div>
        <div><br/></div>
        <div style="border:1px solid #ccc;" hidden="hidden">
            <table style="width:100%;padding: 5px 5px 5px 5px;">
                <tr><td colspan="8" style="height:24px"><strong>BM STATUS STATISTICS</strong></td></tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="lblStatus1" Text="GL APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal1" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="lblStatus2" Text="ACCREDITOR APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal2" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label1" Text="RETURN TO EE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal3" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label2" Text="TE WAITING" OnClick="lblStatus1_Click" /></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal4" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label3" Text="RETURN TO TE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal5" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label4" Text="BM CLOSED" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal6" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label5" Text="ON GOING ADJUSTMENT" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal7" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label11" Text="EE TURNOVER APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal8" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label14" Text="OCAP BM RESOLVED" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal9" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label6" Text="ON GOING EE REPAIR" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal10" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label10" Text="TE TURNOVER APPROVAL" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal11" Text="0" /><td>&nbsp;</td></td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label13" Text="VOID BM REQUEST" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal12" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label7" Text="TE REPAIR DONE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal13" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label9" Text="ACCREDITOR RETURN TO TE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal14" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label12" Text="INVALID REQUEST" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal15" Text="0" /></td>
                </tr>
                <tr>
                    <td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="Label8" Text="EE REPAIR DONE" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal16" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"><asp:LinkButton runat="server" ID="LinkButton1" Text="TE RETURNED TO ACCREDITOR" OnClick="lblStatus1_Click"/></td><td style="background-color:lightblue;width:8.33%"><asp:Label runat="server" ID="lblStatTotal17" Text="0" /></td><td>&nbsp;</td><td style="background-color:lightgray;width:25%"></td><td style="background-color:lightblue;width:8.33%">&nbsp;</td>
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
                    <td style="height:32px; background-color:yellow; color:black; font-weight:800; text-align:center;">
                        &nbsp;OP TO GL APPROVAL: <asp:Label runat="server" ID="lblGLTotal" Text="0" CssClass=""/> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <td style="height:32px; background-color:red; color:white; font-weight:800; text-align:center;">
                        &nbsp;TE BM REMAIN: <asp:Label runat="server" ID="lblPMTotal" Text="0" /> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <%--<td  style="height:32px; background-color:green; color:white; font-weight:800; text-align:center;">
                        &nbsp;EE REMAINING APPROVAL: <asp:Label runat="server" ID="lblEETotal" Text="0"/> &nbsp;
                    </td>--%>
                    <td>&nbsp;</td>
                    <td  style="height:32px; background-color:lawngreen; color:black; font-weight:800; text-align:center;">
                        &nbsp;TE TO GL APPROVAL: <asp:Label runat="server" ID="lblGLCTotal" Text="0"/> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <td  style="height:32px; background-color:cornflowerblue; color:black; font-weight:800; text-align:center;">
                        &nbsp;RETURN TO TE: <asp:Label runat="server" ID="lblRET2TE" Text="0"/> &nbsp;
                    </td>
                    <td>&nbsp;</td>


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
        <div style="width:100%; text-align:left; margin-bottom:1px"><asp:Button ID="HiddenButton" style="display:none;" OnClientClick="return false;" runat="server" Text="Button"></asp:Button>
            
            Process: <asp:DropDownList ID="ddlProcID" runat="server" Visible="True">
                <asp:ListItem>ALL</asp:ListItem>
                <asp:ListItem Value="FL">FL</asp:ListItem>
                <asp:ListItem Value="FT">FT</asp:ListItem>
                <asp:ListItem Value="TP">TP</asp:ListItem>
            </asp:DropDownList>&nbsp;
            LOCATION: <asp:DropDownList ID="ddlLocID" runat="server" Visible="True">
                <asp:ListItem>All Location</asp:ListItem>
                <asp:ListItem Value="LSI1-2F">LSI1</asp:ListItem>
                <asp:ListItem>LSI2-1F</asp:ListItem>
                <asp:ListItem>LSI2-2F</asp:ListItem>
                <asp:ListItem>LSI2-3F</asp:ListItem>
                <asp:ListItem Value="LSI3-2F">LSI3</asp:ListItem>
            </asp:DropDownList>
            
            &nbsp;<asp:TextBox runat="server" ID="tbxDateFrom" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateFrom_TextChanged" Width="150px" Visible="False"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxDateFrom" />
    &nbsp; 
            <asp:TextBox ID="tbxDateTo" runat="server" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateTo_TextChanged" Width="150px" Visible="False"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxDateTo" />
    &nbsp; 
            BM STATUS:
            <asp:DropDownList ID="ddlProcessList" runat="server" CssClass="css-combobox10" AutoPostBack="True" Width="300px">
                
            </asp:DropDownList>
            &nbsp;<asp:Button ID="btnRefreshStats" runat="server" Text="Refresh" style="" OnClick="btnRefreshStats_Click"/>
        </div>
   <asp:Panel ID="Panel1" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center" DefaultButton="HiddenButton">
        <div>

        </div>
        
    
    
        <div style="text-align: left">
        <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="bmID" Style="margin-right: 0px" OnPageIndexChanging="GridView1_PageIndexChanging" PageSize="40">
            <Columns>
                <asp:TemplateField ItemStyle-HorizontalAlign="Center">
                    <ItemTemplate>
                        <asp:LinkButton ID="btnSelect" runat="server" Text ="Select"  CommandName="Select" CommandArgument='<%# Eval("bmID") %>'>Select</asp:LinkButton>
                    </ItemTemplate>
                    <HeaderStyle ForeColor="#F9F9F9" />
                    <ItemStyle/>

                </asp:TemplateField>
                <asp:BoundField DataField="Priority" HeaderText="PRIORITY/NORMAL" />
                <asp:BoundField DataField="BMStatus" HeaderText="BM STATUS" />
                <asp:BoundField DataField="Process" HeaderText="PROCESS">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="Location" HeaderText="LOCATION">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="CurrentTE" HeaderText="TE IN-CHARGE">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="PMCategory" HeaderText="CLASSIFICATION">
                <HeaderStyle Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME" >
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="DeviceName" HeaderText="DEVICE NAME">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="TestFlow" HeaderText="PROCESS_FLOW" />
                <asp:BoundField DataField="TestNoNG" HeaderText="NG TEST">
                </asp:BoundField>
                <asp:BoundField DataField="LotNG" HeaderText="NG DATA" />
                <asp:BoundField DataField="OPPosition" HeaderText="LOT_CONDITION" />
                <asp:BoundField DataField="MCType" HeaderText="TESTER TYPE">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                    <asp:BoundField DataField="TesterNo" HeaderText="TESTER NO">
                </asp:BoundField>
                <asp:BoundField DataField="Designation" HeaderText="DESIGNATION" />
                <asp:BoundField DataField="CellLine" HeaderText="CELL LINE" />
                <asp:BoundField DataField="MCNo" HeaderText="MC NO">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME" Visible="False">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}"--%>
                <asp:BoundField DataField="TimeOfRequest" HeaderText="TIME OF REQUEST" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="True" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}"--%>
                <asp:BoundField DataField="StartOfRepair" HeaderText="DATE CONFIRMED" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}"--%>
                <asp:BoundField DataField="EndOfRepair" HeaderText="FINISH DATE" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestedBy" HeaderText="OP IN-CHARGE">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="LOTNo" HeaderText="LOT NO." Visible="False">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestItem" HeaderText="REQUEST ITEM" Visible="False">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="True" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed" HeaderText="ELAPSED TIME" Visible="False">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqBy" HeaderText="GL CONFIRMED REQUEST BY" Visible="False">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqDate" HeaderText="GL CONFIRMED REQUEST BY" Visible="False">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed2" HeaderText="GL ELAPSED TIME" Visible="False">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqBy" HeaderText="PM CONFIRMED REQUEST BY" Visible="False">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqDate" HeaderText="PM CONFIRMED REQUEST DATE" Visible="False">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed3" HeaderText="REPAIR TIME" Visible="False">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                <ItemStyle Wrap="False" />
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="SpecialDevName" HeaderText="SPECIAL DEVICE" Visible="False">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" Width="0"/>
                    <ItemStyle Wrap="False"/>
                </asp:BoundField>
                <asp:BoundField DataField="BMCaseDefectModeName" HeaderText="DEFECT MODE" Visible="False">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" Width="0"/>
                    <ItemStyle Wrap="False"/>
                </asp:BoundField>
                
                <asp:BoundField DataField="bmID" HeaderText="Record ID" Visible="False" />
                
            </Columns>
            <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
            <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
            <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
            <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Smaller" />
        </asp:GridView>
    </div>
    </asp:Panel>
    </div>
    
</asp:Content>
