<%@ Page Title="Dash Board" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="DashBoard.aspx.vb" Inherits="eMaintenanceSystem.DashBoard" %>

<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>


<asp:Content ID="PageStylesContent" ContentPlaceHolderID="PageStyles" runat="server">
    <link rel="stylesheet" href="<%: ResolveUrl("~/Assets/CSS/pages/pm-dashboard.css") %>" />
</asp:Content>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    <h2><asp:Label id="userData_Position" runat="server" /> <%: " " + Title %></h2>
    <p>You're under <asp:Label id="userData_Location" runat="server" /> <asp:Label id="userData_Process" runat="server" /> Process | <strong>PM REQUEST</strong>.     &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<asp:Button ID="btnRefreshStats" runat="server" Text="Refresh Data" OnClick="btnRefreshStats_Click" CssClass="ems-height-48"/>&nbsp;&nbsp;<asp:Button ID="btnExportMHExcel" runat="server" Text="Download Raw Data" CssClass="ems-height-48"/>
        <asp:Timer ID="tmrRefreshStats" runat="server" Interval="300000" OnTick="tmrRefreshStats_Tick">
        </asp:Timer>
    </p>
    <div>
       <table>
           <tr><td class="pm-dash-layout-01">PM ANDON: </td><td>&nbsp;</td><td><asp:LinkButton runat="server" ID="lblPMAndonCount" Text="0" OnClick="lblPMAndonCount_Click" CssClass="ems-text-danger ems-weight-bold"></asp:LinkButton>  </td></tr>
           
       </table>
    </div>
    <div class="pm-dash-layout-02">
        <table> 
            <tr>
                <td class="pm-dash-layout-03">
                    &nbsp;GL REMAINING APPROVAL: &nbsp;<asp:LinkButton runat="server" ID="lblGLTotal" Text="0" OnClick="lblGLTotal_Click" CssClass="ems-text-inverse"> </asp:LinkButton> &nbsp;</td>
                <td>&nbsp;</td>
                <td class="pm-dash-layout-04">
                    &nbsp;PM REMAINING APPROVAL: <asp:LinkButton runat="server" ID="lblPMTotal" Text="0" OnClick="lblPMTotal_Click" CssClass="ems-text-inverse"></asp:LinkButton> &nbsp;
                </td>
                <td>&nbsp;</td>
                <td class="pm-dash-layout-05" >
                    &nbsp;EE REMAINING APPROVAL: <asp:LinkButton runat="server" ID="lblEETotal" Text="0" OnClick="lblEETotal_Click" CssClass="ems-text-inverse"></asp:LinkButton> &nbsp;
                </td>
                <td>&nbsp;</td>
                <td class="pm-dash-layout-06" >
                    &nbsp;GL CONFIRMATION (BM Repair Done): <asp:LinkButton runat="server" ID="lblPMPETotal" Text="0" OnClick="lblPMPETotal_Click" CssClass="ems-text-inverse"> </asp:LinkButton> &nbsp;
                </td>
                <td>&nbsp;<asp:HiddenField runat="server" Value="0" id="initSqlSearchCrit"/><asp:HiddenField runat="server" Value="" id="hfSearchCrit"/><asp:HiddenField runat="server" Value="" id="HiddenField1"/></td>
                <td class="pm-dash-layout-07">&nbsp;</td>
                <td class="pm-dash-layout-08">
                    DEVICE: <asp:TextBox runat="server" ID="tbxDeviceName" CssClass="ems-width-90"></asp:TextBox> <br/>
                    <asp:CheckBox ID="cbIsSpecialDev" runat="server" Text="SPECIAL DEVICE" AutoPostBack="true" OnCheckedChanged="cbIsSpecialDev_CheckedChanged" CssClass="ems-weight-normal"/>
                </td>
                <td class="pm-dash-layout-07">&nbsp;</td>
                <td class="pm-dash-layout-09">Search:<br />BM Case:</td>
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

    <asp:Panel ID="Panel1" runat="server" ScrollBars="Horizontal" DefaultButton="HiddenButton" CssClass="ems-width-100-pct ems-align-center">
        
        <div>

        </div>
        <div class="pm-dash-layout-10"><asp:Button ID="HiddenButton" OnClientClick="return false;" runat="server" Text="Button" CssClass="ems-initially-hidden"></asp:Button>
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
    
    
    <div class="pm-dash-layout-11">
        <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid-no-right-margin ems-grid" DataKeyNames="bmID" OnPageIndexChanging="GridView1_PageIndexChanging" OnRowDataBound="GridView1_RowDataBound" PageSize="20">
            <Columns>
                <asp:CommandField ButtonType="Button" HeaderText="SELECT" ShowSelectButton="True">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                </asp:CommandField>
                <asp:BoundField DataField="Process" HeaderText="Process">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="Location" HeaderText="Location">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PMCategory" HeaderText="PM CATEGORY">
                    <HeaderStyle CssClass="ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="MCNo" HeaderText="MC No.">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="MCType" HeaderText="MCType">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                    <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="DeviceName" HeaderText="DEVICE NAME">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="LOTNo" HeaderText="LOT NO.">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestItem" HeaderText="REQUEST ITEM">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-wrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestedBy" HeaderText="REQUESTED BY">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="TimeOfRequest" HeaderText="TIME OF REQUEST">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-wrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed" HeaderText="ELAPSED TIME">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="BMStatus" HeaderText="BM STATUS">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqBy" HeaderText="GL CONFIRMED REQUEST BY">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqDate" HeaderText="GL CONFIRMED REQUEST BY">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed2" HeaderText="GL ELAPSED TIME">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqBy" HeaderText="PM CONFIRMED REQUEST BY">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqDate" HeaderText="PM CONFIRMED REQUEST DATE">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="StartOfRepair" HeaderText="START OF REPAIR">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="EndOfRepair" HeaderText="END OF REPAIR">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed3" HeaderText="REPAIR TIME">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RepairedByEnd" HeaderText="REPAIRED BY">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="SpecialDevName" HeaderText="SPECIAL DEVICE">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap ems-width-0"/>
                    <ItemStyle CssClass="ems-nowrap"/>
                </asp:BoundField>
                <asp:BoundField DataField="BMCaseDefectModeName" HeaderText="DEFECT MODE">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap ems-width-0"/>
                    <ItemStyle CssClass="ems-nowrap"/>
                </asp:BoundField>
                
            </Columns>
            <EditRowStyle CssClass="ems-align-center ems-align-middle" />
            <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
            <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
            <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-legacy-sm" />
        </asp:GridView>
    </div>
    <div>
        
    </div>
    </asp:Panel>
</asp:Content>


