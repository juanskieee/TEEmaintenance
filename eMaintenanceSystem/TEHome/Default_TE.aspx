<%@ Page Title="Home Page" Language="VB" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Default_TE.aspx.vb" Inherits="eMaintenanceSystem._Default_TE" %>

<asp:Content ID="PageStylesContent" ContentPlaceHolderID="PageStyles" runat="server">
    <link rel="stylesheet" href="<%: ResolveUrl("~/Assets/CSS/pages/te-home.css") %>" />
</asp:Content>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server" DefaultButton="HiddenButton">


    <div>
        <div><br/></div>
        <div class="te-home-layout-01" hidden="hidden">
            <table class="te-home-layout-02">
                <tr><td class="te-home-layout-03" colspan="8"><strong>BM STATUS STATISTICS</strong></td></tr>
                <tr>
                    <td class="te-home-layout-04"><asp:LinkButton runat="server" ID="lblStatus1" Text="GL APPROVAL" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal1" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="lblStatus2" Text="ACCREDITOR APPROVAL" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal2" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label1" Text="RETURN TO EE" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal3" Text="0" /></td>
                </tr>
                <tr>
                    <td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label2" Text="TE WAITING" OnClick="lblStatus1_Click" /></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal4" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label3" Text="RETURN TO TE" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal5" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label4" Text="BM CLOSED" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal6" Text="0" /></td>
                </tr>
                <tr>
                    <td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label5" Text="ON GOING ADJUSTMENT" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal7" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label11" Text="EE TURNOVER APPROVAL" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal8" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label14" Text="OCAP BM RESOLVED" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal9" Text="0" /></td>
                </tr>
                <tr>
                    <td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label6" Text="ON GOING EE REPAIR" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal10" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label10" Text="TE TURNOVER APPROVAL" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal11" Text="0" /><td>&nbsp;</td></td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label13" Text="VOID BM REQUEST" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal12" Text="0" /></td>
                </tr>
                <tr>
                    <td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label7" Text="TE REPAIR DONE" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal13" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label9" Text="ACCREDITOR RETURN TO TE" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal14" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label12" Text="INVALID REQUEST" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal15" Text="0" /></td>
                </tr>
                <tr>
                    <td class="te-home-layout-04"><asp:LinkButton runat="server" ID="Label8" Text="EE REPAIR DONE" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal16" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"><asp:LinkButton runat="server" ID="LinkButton1" Text="TE RETURNED TO ACCREDITOR" OnClick="lblStatus1_Click"/></td><td class="te-home-layout-05"><asp:Label runat="server" ID="lblStatTotal17" Text="0" /></td><td>&nbsp;</td><td class="te-home-layout-04"></td><td class="te-home-layout-05">&nbsp;</td>
                </tr>
            </table>
        </div>
        
        <div>
            <asp:Timer ID="tmrRefrehData" runat="server" OnTick="tmrRefrehData_Tick" Interval="300000"></asp:Timer>
        </div>
        <br />
        <div class="te-home-layout-06">
            <table>
                <tr>
                    <td class="te-home-layout-07">
                        &nbsp;OP TO GL APPROVAL: <asp:Label runat="server" ID="lblGLTotal" Text="0" CssClass=""/> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <td class="te-home-layout-08">
                        &nbsp;TE BM REMAIN: <asp:Label runat="server" ID="lblPMTotal" Text="0" /> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <%--<td  style="height:32px; background-color:green; color:white; font-weight:800; text-align:center;">
                        &nbsp;EE REMAINING APPROVAL: <asp:Label runat="server" ID="lblEETotal" Text="0"/> &nbsp;
                    </td>--%>
                    <td>&nbsp;</td>
                    <td class="te-home-layout-09" >
                        &nbsp;TE TO GL APPROVAL: <asp:Label runat="server" ID="lblGLCTotal" Text="0"/> &nbsp;
                    </td>
                    <td>&nbsp;</td>
                    <td class="te-home-layout-10" >
                        &nbsp;RETURN TO TE: <asp:Label runat="server" ID="lblRET2TE" Text="0"/> &nbsp;
                    </td>
                    <td>&nbsp;</td>


                    <td>&nbsp;<asp:HiddenField runat="server" Value="0" id="initSqlSearchCrit"/></td>
                    <td>&nbsp;<asp:HiddenField runat="server" Value="" id="hfSearchCrit"/></td>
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
        <div class="te-home-layout-11"><asp:Button ID="HiddenButton" OnClientClick="return false;" runat="server" Text="Button" CssClass="ems-initially-hidden"></asp:Button>
            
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
            
            &nbsp;<asp:TextBox runat="server" ID="tbxDateFrom" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateFrom_TextChanged" Visible="False" CssClass="ems-width-150"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxDateFrom" />
    &nbsp; 
            <asp:TextBox ID="tbxDateTo" runat="server" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateTo_TextChanged" Visible="False" CssClass="ems-width-150"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxDateTo" />
    &nbsp; 
            BM STATUS:
            <asp:DropDownList ID="ddlProcessList" runat="server" CssClass="css-combobox10 ems-width-300" AutoPostBack="True">
                
            </asp:DropDownList>
            &nbsp;<asp:Button ID="btnRefreshStats" runat="server" Text="Refresh" OnClick="btnRefreshStats_Click"/>
        </div>
   <asp:Panel ID="Panel1" runat="server" ScrollBars="Horizontal" DefaultButton="HiddenButton" CssClass="ems-width-100-pct ems-align-center">
        <div>

        </div>
        
    
    
        <div class="te-home-layout-12">
        <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover ems-grid-no-right-margin ems-grid" DataKeyNames="bmID" OnPageIndexChanging="GridView1_PageIndexChanging" PageSize="40">
            <Columns>
                <asp:TemplateField>
                    <ItemTemplate>
                        <asp:LinkButton ID="btnSelect" runat="server" Text ="Select"  CommandName="Select" CommandArgument='<%# Eval("bmID") %>'>Select</asp:LinkButton>
                    </ItemTemplate>
                    <HeaderStyle CssClass="ems-text-off-white" />
                    <ItemStyle CssClass="ems-align-center"/>

                </asp:TemplateField>
                <asp:BoundField DataField="Priority" HeaderText="PRIORITY/NORMAL" />
                <asp:BoundField DataField="BMStatus" HeaderText="BM STATUS" />
                <asp:BoundField DataField="Process" HeaderText="PROCESS">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="Location" HeaderText="LOCATION">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                    <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="CurrentTE" HeaderText="TE IN-CHARGE">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PMCategory" HeaderText="CLASSIFICATION">
                <HeaderStyle CssClass="ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME" >
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="DeviceName" HeaderText="DEVICE NAME">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="TestFlow" HeaderText="PROCESS_FLOW" />
                <asp:BoundField DataField="TestNoNG" HeaderText="NG TEST">
                </asp:BoundField>
                <asp:BoundField DataField="LotNG" HeaderText="NG DATA" />
                <asp:BoundField DataField="OPPosition" HeaderText="LOT_CONDITION" />
                <asp:BoundField DataField="MCType" HeaderText="TESTER TYPE">
                    <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                    <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                    <asp:BoundField DataField="TesterNo" HeaderText="TESTER NO">
                </asp:BoundField>
                <asp:BoundField DataField="Designation" HeaderText="DESIGNATION" />
                <asp:BoundField DataField="CellLine" HeaderText="CELL LINE" />
                <asp:BoundField DataField="MCNo" HeaderText="MC NO">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}"--%>
                <asp:BoundField DataField="TimeOfRequest" HeaderText="TIME OF REQUEST" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-wrap" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}"--%>
                <asp:BoundField DataField="StartOfRepair" HeaderText="DATE CONFIRMED" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}"--%>
                <asp:BoundField DataField="EndOfRepair" HeaderText="FINISH DATE" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestedBy" HeaderText="OP IN-CHARGE">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="LOTNo" HeaderText="LOT NO." Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestItem" HeaderText="REQUEST ITEM" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-wrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed" HeaderText="ELAPSED TIME" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqBy" HeaderText="GL CONFIRMED REQUEST BY" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="GLConfirmOPReqDate" HeaderText="GL CONFIRMED REQUEST BY" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed2" HeaderText="GL ELAPSED TIME" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqBy" HeaderText="PM CONFIRMED REQUEST BY" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="PMConfirmGLOPReqDate" HeaderText="PM CONFIRMED REQUEST DATE" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="RequestElapsed3" HeaderText="REPAIR TIME" Visible="False">
                <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap" />
                <ItemStyle CssClass="ems-nowrap" />
                <HeaderStyle CssClass="ems-align-center ems-nowrap" />
                <ItemStyle CssClass="ems-align-center ems-nowrap" />
                </asp:BoundField>
                <asp:BoundField DataField="SpecialDevName" HeaderText="SPECIAL DEVICE" Visible="False">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap ems-width-0"/>
                    <ItemStyle CssClass="ems-nowrap"/>
                </asp:BoundField>
                <asp:BoundField DataField="BMCaseDefectModeName" HeaderText="DEFECT MODE" Visible="False">
                    <HeaderStyle CssClass="ems-align-center ems-align-middle ems-nowrap ems-width-0"/>
                    <ItemStyle CssClass="ems-nowrap"/>
                </asp:BoundField>
                
                <asp:BoundField DataField="bmID" HeaderText="Record ID" Visible="False" />
                
            </Columns>
            <EditRowStyle CssClass="ems-align-center ems-align-middle" />
            <HeaderStyle CssClass="headerClass ems-font-ui ems-size-legacy-xs ems-align-center ems-align-middle ems-nowrap" />
            <PagerStyle CssClass="ems-font-pager ems-size-legacy-lg ems-align-middle" />
            <RowStyle CssClass="ems-align-center ems-align-middle ems-font-ui ems-size-relative-sm" />
        </asp:GridView>
    </div>
    </asp:Panel>
    </div>
    
</asp:Content>
