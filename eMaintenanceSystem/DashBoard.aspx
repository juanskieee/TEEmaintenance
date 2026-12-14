<%@ Page Title="Dash Board" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="DashBoard.aspx.vb" Inherits="eMaintenanceSystem.DashBoard" %>

<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>


<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    <h2><asp:Label id="userData_Position" runat="server" /> <%: " " + Title %></h2>
    <p>You're under <asp:Label id="userData_Location" runat="server" /> <asp:Label id="userData_Process" runat="server" /> Process | <strong>PM REQUEST</strong>.     &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<asp:Button ID="btnRefreshStats" runat="server" Text="Refresh Data" style="height:48px" OnClick="btnRefreshStats_Click"/>&nbsp;&nbsp;<asp:Button ID="btnExportMHExcel" runat="server" Text="Download Raw Data" style="height:48px"/>
        <asp:Timer ID="tmrRefreshStats" runat="server" Interval="300000" OnTick="tmrRefreshStats_Tick">
        </asp:Timer>
    </p>
    <div>
       <table>
           <tr><td style="font-weight:800">PM ANDON: </td><td>&nbsp;</td><td><asp:LinkButton runat="server" ID="lblPMAndonCount" Text="0" OnClick="lblPMAndonCount_Click" ForeColor="Red" Font-Bold="true"></asp:LinkButton>  </td></tr>
           
       </table>
    </div>
    <div style="align-content:center;width:100%; align-items:center">
        <table> 
            <tr>
                <td style="height:22px; background-color:#CEB303; color:white; font-weight:600; text-align:center;">
                    &nbsp;GL REMAINING APPROVAL: &nbsp;<asp:LinkButton runat="server" ID="lblGLTotal" Text="0" OnClick="lblGLTotal_Click" ForeColor="White"> </asp:LinkButton> &nbsp;</td>
                <td>&nbsp;</td>
                <td style="height:22px; background-color:red; color:white; font-weight:600; text-align:center;">
                    &nbsp;PM REMAINING APPROVAL: <asp:LinkButton runat="server" ID="lblPMTotal" Text="0" OnClick="lblPMTotal_Click" ForeColor="White"></asp:LinkButton> &nbsp;
                </td>
                <td>&nbsp;</td>
                <td  style="height:22px; background-color:green; color:white; font-weight:600; text-align:center;">
                    &nbsp;EE REMAINING APPROVAL: <asp:LinkButton runat="server" ID="lblEETotal" Text="0" OnClick="lblEETotal_Click" ForeColor="White"></asp:LinkButton> &nbsp;
                </td>
                <td>&nbsp;</td>
                <td  style="height:22px; background-color:gold; color:white; font-weight:600; text-align:center;">
                    &nbsp;GL CONFIRMATION (BM Repair Done): <asp:LinkButton runat="server" ID="lblPMPETotal" Text="0" OnClick="lblPMPETotal_Click" ForeColor="White"> </asp:LinkButton> &nbsp;
                </td>
                <td>&nbsp;<asp:HiddenField runat="server" Value="0" id="initSqlSearchCrit"/><asp:HiddenField runat="server" Value="" id="hfSearchCrit"/><asp:HiddenField runat="server" Value="" id="HiddenField1"/></td>
                <td style="width:15px">&nbsp;</td>
                <td style="width:150px">
                    DEVICE: <asp:TextBox runat="server" ID="tbxDeviceName" Width="90px"></asp:TextBox> <br/>
                    <asp:CheckBox ID="cbIsSpecialDev" runat="server" Text="SPECIAL DEVICE" Font-Bold="false" AutoPostBack="true" OnCheckedChanged="cbIsSpecialDev_CheckedChanged"/>
                </td>
                <td style="width:15px">&nbsp;</td>
                <td style="width:100px">Search:<br />BM Case:</td>
                <td>&nbsp;</td>
                <td><asp:TextBox runat="server" ID="tbxSearch"  CssClass="css-input80"/><br />
                    <asp:DropDownList ID="ddlFilter" runat="server" CssClass="css-combobox80" AutoPostBack="True">
                
                    </asp:DropDownList>
                </td>
                <td>&nbsp;</td>
                <td><asp:Button runat="server" ID="btnFind" Text="FIND BM" OnClick="btnFind_Click"/> </td>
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

        .css-combobox20 {
            padding: 1px;
            border: thin solid #ccc;
            width: 20%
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
            <%if userData_Position.Text = "PE" Or userData_Position.Text = "PEI" Or userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Then %>
            Process: <asp:DropDownList ID="ddlProcID" runat="server" Visible="True" AutoPostBack="true" OnSelectedIndexChanged="ddlProcID_SelectedIndexChanged">
            </asp:DropDownList>&nbsp;
            <% End if %>
            <%if userData_Position.Text = "PE" Or userData_Position.Text = "PEI" Or userData_Position.Text = "CC" Or userData_Position.Text = "VIS" Or (userData_Position.Text = "PM" And userData_Process.Text = "DB") Or (userData_Position.Text = "PMI" And userData_Process.Text = "DB") Or (userData_Position.Text = "PMI" And userData_Process.Text = "MP") Or (userData_Position.Text = "PM" And userData_Process.Text = "MP") Or (userData_Position.Text = "PMI" And userData_Process.Text = "TP") Or (userData_Position.Text = "PM" And userData_Process.Text = "TP") Or (userData_Position.Text = "PMI" And userData_Process.Text = "FL") Or (userData_Position.Text = "PM" And userData_Process.Text = "FL") Or (userData_Position.Text = "PMI" And userData_Process.Text = "WB") Or (userData_Position.Text = "PM" And userData_Process.Text = "WB") Or (userData_Position.Text = "PMI" And userData_Process.Text = "FT") Or (userData_Position.Text = "PM" And userData_Process.Text = "FT") Or (userData_Position.Text = "PMI" And userData_Process.Text = "PL") Or (userData_Position.Text = "PM" And userData_Process.Text = "PL") Or (userData_Position.Text = "PM" And userData_Process.Text = "DC") Or (userData_Position.Text = "PMI" And userData_Process.Text = "DC") Then %>
            LOCATION: <asp:DropDownList ID="ddlLocID" runat="server" Visible="True" AutoPostBack="true" OnSelectedIndexChanged="ddlLocID_SelectedIndexChanged">
            </asp:DropDownList>
            <% end if %>
    &nbsp;DATE FROM:<asp:TextBox runat="server" ID="tbxDateFrom" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateFrom_TextChanged"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxDateFrom" />
    &nbsp; TO
            <asp:TextBox ID="tbxDateTo" runat="server" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateTo_TextChanged"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxDateTo" />
    &nbsp; 
            BM STATUS:
            <asp:DropDownList ID="ddlProcessList" runat="server" CssClass="css-combobox10" AutoPostBack="True">
                
            </asp:DropDownList>
            &nbsp;
            
        </div>
    
    
    <div style="text-align: left">
        <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="bmID" Style="margin-right: 0px" OnPageIndexChanging="GridView1_PageIndexChanging" OnRowDataBound="GridView1_RowDataBound" PageSize="20">
            <Columns>
                <asp:CommandField ButtonType="Button" HeaderText="SELECT" ShowSelectButton="True">
                    <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                </asp:CommandField>
                <asp:BoundField DataField="Process" HeaderText="Process">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="Location" HeaderText="Location">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                    <ItemStyle Wrap="False" />
                </asp:BoundField>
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
                <asp:BoundField DataField="EndOfRepair" HeaderText="END OF REPAIR">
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
                <asp:BoundField DataField="SpecialDevName" HeaderText="SPECIAL DEVICE">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" Width="0"/>
                    <ItemStyle Wrap="False"/>
                </asp:BoundField>
                <asp:BoundField DataField="BMCaseDefectModeName" HeaderText="DEFECT MODE">
                    <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" Width="0"/>
                    <ItemStyle Wrap="False"/>
                </asp:BoundField>
                
            </Columns>
            <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
            <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" CssClass="headerClass" />
            <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
            <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="Small" />
        </asp:GridView>
    </div>
    <div>
        
    </div>
    </asp:Panel>
</asp:Content>


