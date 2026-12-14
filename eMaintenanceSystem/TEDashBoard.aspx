<%@ Page Title="Dash Board" Language="vb" AutoEventWireup="true" MasterPageFile="~/Site.Master" CodeBehind="TEDashBoard.aspx.vb" Inherits="eMaintenanceSystem.TEDashBoard" %>

<%@ MasterType VirtualPath="~/Site.Master" %>
<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>



<asp:Content ID="PageStylesContent" ContentPlaceHolderID="PageStyles" runat="server">
    <link runat="server" rel="stylesheet" href="~/Assets/CSS/pages/te-dashboard.css" />
</asp:Content>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    <script type="text/javascript">
        function DoValidateForm(vForm) {
        if (Page_ClientValidate(vForm)) {
            return confirm('Please confirm the said request, do you want to continue?');
        } else {
            Alert("Please select setting for this request");
        } 
        return false;
    }
    </script>
    
    <h2><b>
        <asp:Label ID="userData_Position" runat="server" />
        <%: " " + Title %> </b></h2>
    <p>
        You're under
        <asp:Label ID="userData_Location" runat="server" />
        <asp:Label ID="userData_Process" runat="server" />
        Process | <strong>TE REQUEST</strong>.     &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<asp:Button ID="btnRefreshStats" runat="server" Text="Refresh Data" Style="height: 48px" Visible="false" />&nbsp;&nbsp;
        <asp:Timer ID="tmrRefreshStats" runat="server" Interval="300000" Enabled="False">
        </asp:Timer>
    </p>

    <div>
        <table id="TETableRequestCount" runat="server" class="tablecenter" border="1" style="width: 60%;">
            <tr>
                <th class="auto-style3 te-dash-layout-01" colspan="6"><% %></th>
                <th class="auto-style1 te-dash-layout-01" colspan="4">LONG BM</th>
            </tr>
            <tr>


                <td class="te-dash-layout-02" rowspan="2">T.O</td>
                <td class="te-dash-layout-02" colspan="2">1st Shift</td>
                <td class="te-dash-layout-02" colspan="2">2nd Shift</td>
                <td class="te-dash-layout-02" rowspan="2">REMAIN</td>

                <td class="te-dash-layout-03" rowspan="2">> 6 Hours</td>
                <td class="te-dash-layout-03" rowspan="2">> 12 Hours</td>
                <td class="te-dash-layout-03" rowspan="2">> 24 Hours</td>
                <td class="te-dash-layout-03" rowspan="2">> 48 Hours</td>
            </tr>
            <tr>


                <td class="auto-style6 te-dash-layout-04">IN</td>
                <td class="auto-style6 te-dash-layout-04">OUT</td>
                <td class="auto-style6 te-dash-layout-04">IN</td>
                <td class="auto-style6 te-dash-layout-04">OUT</td>

            </tr>
            <tr>


                <td class="te-dash-layout-05">
                    <asp:Label ID="lblTO" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-05">
                    <asp:Label ID="lblIN_1" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-05">
                    <asp:Label ID="lblOUT_1" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-05">
                    <asp:Label ID="lblIN_2" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-05">
                    <asp:Label ID="lblOUT_2" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-05">
                    <asp:Label ID="lblRemain" runat="server">0</asp:Label></td>

                <td class="te-dash-layout-06">
                    <asp:Label ID="lblHrs_1" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-06">
                    <asp:Label ID="lblHrs_2" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-06">
                    <asp:Label ID="lblHrs_3" runat="server">0</asp:Label></td>
                <td class="te-dash-layout-06">
                    <asp:Label ID="lblHrs_4" runat="server">0</asp:Label></td>

            </tr>

        </table>
    </div>


    <div class="clearfix">
        <p class="pull-left form-control-static"><strong>TE ANDON:</strong> <asp:LinkButton runat="server" ID="lblPMAndonCount" Text="0" OnClick="lblPMAndonCount_Click" ForeColor="Red" Font-Bold="true"></asp:LinkButton></p>
        <div class="dropdown pull-right">
            <strong class="text-nowrap">RAW DATA:</strong>
            <button type="button" class="btn btn-default btn-sm dropdown-toggle" data-toggle="dropdown" aria-haspopup="true" aria-expanded="false">
                Download Raw Data <span class="caret"></span>
            </button>
            <ul class="dropdown-menu dropdown-menu-right">
                <li class="panel-body" onclick="event.stopPropagation();">
                    <div class="form-group">
                        <label for="<%= ddlRawData.ClientID %>">Raw data category</label>
                        <asp:DropDownList ID="ddlRawData" runat="server" ForeColor="#222222" BorderColor="#767676" AutoPostBack="False" CssClass="form-control input-sm" onkeydown="if (event.keyCode !== 27) event.stopPropagation();">
                    </asp:DropDownList>
                    </div>
                    <asp:Button ID="btnExportMHExcel" runat="server" ForeColor="#222222" BorderColor="#767676" Text="Download" CssClass="btn btn-default btn-sm btn-block" />
                </li>
            </ul>
        </div>
    </div>

    <div class="te-dash-layout-07">
        <table class="te-dash-layout-08">
            <tr class="te-dash-layout-09">
                <td class="te-dash-layout-10">&nbsp;OP TO GL APPROVAL: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblGLTotal" Text="0" OnClick="lblGLTotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;</td>
                <td class="te-dash-layout-11">&nbsp;TE RETURN TO GL: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblTEretGL" Text="0" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;</td>
                <td class="te-dash-layout-12">&nbsp;TE BM REMAIN:
                    <br />
                    <asp:LinkButton runat="server" ID="lblPMTotal" Text="0" OnClick="lblPMTotal_Click" ForeColor="Black"></asp:LinkButton>
                    &nbsp;
                </td>
                <td class="te-dash-layout-13">&nbsp;TE REPAIR DONE TO GL:
                    <br />
                    <asp:LinkButton runat="server" ID="lblPMPETotal" Text="0" OnClick="lblPMPETotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;
                </td>
                <td class="te-dash-layout-14">ACCREDITOR RETURNED TO TE:<br />
                    <asp:LinkButton runat="server" ID="lblRettoTETotal" Text="0" OnClick="lblRettoTETotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;
                </td>

                <td class="te-dash-layout-15">&nbsp;TE RETURNED TO ACCREDITOR: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblRettoAccTotal" Text="0" OnClick="lblRettoAccTotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;
                </td>
            </tr>
        </table>
    </div>




    

    <div>
        <div class="te-dash-layout-16">
        </div>
    </div>
    <asp:Button ID="HiddenButton" Style="display: none;" OnClientClick="return false;" runat="server" Text="Button"></asp:Button>
    <asp:Button ID="Button2" Style="display: none;" OnClientClick="return false;" runat="server" Text="Button"></asp:Button>
    <table class="table table-condensed auto-style7">
        <thead>
            <tr>
                <th class="text-nowrap"><label for="<%= ddlProcID.ClientID %>">PROCESS</label></th>
                <th class="text-nowrap"><label for="<%= ddlLocID.ClientID %>">LOCATION</label></th>
                <th class="text-nowrap"><label for="<%= tbxDateFrom.ClientID %>">DATE FROM</label></th>
                <th class="text-nowrap"><label for="<%= tbxDateTo.ClientID %>">TO</label></th>
                <th class="text-nowrap"><label for="<%= ddlStatus.ClientID %>">BM STATUS</label></th>
                <th class="text-nowrap"><label for="<%= ddlBmClass.ClientID %>">BM CLASSIFICATION</label></th>
                <th class="text-nowrap"><label for="<%= ddlPageSize.ClientID %>">ENTRIES PER PAGE</label></th>
                <th class="text-nowrap text-center"><label for="<%= cbQuality.ClientID %>">QUALITY</label></th>
                <th class="text-nowrap"><label for="<%= tbxSearch.ClientID %>">SEARCH</label></th>
            </tr>
        </thead>
        <tbody>
            <tr>
                <td class="text-nowrap">
                    <asp:DropDownList ID="ddlProcID" runat="server" ForeColor="#222222" BorderColor="#767676" CssClass="form-control input-sm" Visible="True" AutoPostBack="True">
                        <asp:ListItem Value="0">ALL</asp:ListItem>
                        <asp:ListItem Value="FL">FL</asp:ListItem>
                        <asp:ListItem Value="FT">FT</asp:ListItem>
                        <asp:ListItem Value="TP">TP</asp:ListItem>
                        <asp:ListItem Value="MEMS">MEMS</asp:ListItem>
                        <asp:ListItem Value="EDS">EDS</asp:ListItem>
                    </asp:DropDownList>
                </td>
                <td class="text-nowrap">
                    <asp:DropDownList ID="ddlLocID" runat="server" ForeColor="#222222" BorderColor="#767676" CssClass="form-control input-sm" Visible="True" AutoPostBack="True">
                        <asp:ListItem Value="0">All Location</asp:ListItem>
                        <asp:ListItem Value="LSI1-2F">LSI1</asp:ListItem>
                        <asp:ListItem Value="LSI2-1F">LSI2-1F</asp:ListItem>
                        <asp:ListItem Value="LSI2-2F">LSI2-2F</asp:ListItem>
                        <asp:ListItem Value="LSI2-3F">LSI2-3F</asp:ListItem>
                        <asp:ListItem Value="LSI3-2F">LSI3-2F</asp:ListItem>
                        <asp:ListItem Value="LSI3-4F">LSI3-4F</asp:ListItem>
                    </asp:DropDownList>
                </td>
                <td class="text-nowrap">
                    <asp:TextBox runat="server" ForeColor="#222222" BorderColor="#767676" CssClass="form-control input-sm" Columns="10" ID="tbxDateFrom" onkeydown="return false" onpaste="return false" AutoPostBack="True"></asp:TextBox>
                    <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxDateFrom" />
                </td>
                <td class="text-nowrap">
                    <asp:TextBox ID="tbxDateTo" runat="server" ForeColor="#222222" BorderColor="#767676" CssClass="form-control input-sm" Columns="10" onkeydown="return false" onpaste="return false" AutoPostBack="True"></asp:TextBox>
                    <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxDateTo" />
                </td>
                <td class="text-nowrap">
                    <asp:DropDownList ID="ddlStatus" runat="server" ForeColor="#222222" BorderColor="#767676" CssClass="form-control input-sm" AutoPostBack="True">
                    </asp:DropDownList>
                </td>
                <td class="text-nowrap">
                    <asp:DropDownList ID="ddlBmClass" runat="server" ForeColor="#222222" BorderColor="#767676" CssClass="form-control input-sm" AutoPostBack="True">
                    </asp:DropDownList>
                </td>
                <td class="text-nowrap">
                    <asp:DropDownList ID="ddlPageSize" runat="server" ForeColor="#222222" BorderColor="#767676" CssClass="form-control input-sm bm-grid-page-size" AutoPostBack="True" CausesValidation="False">
                        <asp:ListItem Value="10" Selected="True">10</asp:ListItem>
                        <asp:ListItem Value="50">50</asp:ListItem>
                        <asp:ListItem Value="100">100</asp:ListItem>
                    </asp:DropDownList>
                </td>
                <td class="text-nowrap text-center">
                    <div class="form-control-static input-sm"><asp:CheckBox ID="cbQuality" runat="server" AutoPostBack="true" CausesValidation="False" /></div>
                </td>
                <td class="text-nowrap">
                    <div class="input-group input-group-sm">
                        <asp:TextBox runat="server" ForeColor="#222222" BorderColor="#767676" ID="tbxSearch" CssClass="form-control" Columns="15" placeholder="BM ID or other search terms" ToolTip="Search by BM ID, machine, device, lot, package, tester, repaired by or test number NG." />
                        <span class="input-group-btn">
                            <asp:Button runat="server" ForeColor="#222222" BorderColor="#767676" ID="btnFind" Text="FIND BM" CssClass="btn btn-default" />
                        </span>
                    </div>
                </td>
            </tr>
        </tbody>
    </table>

    <asp:Panel ID="Panel1" runat="server" CssClass="bm-grid-table" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center" DefaultButton="HiddenButton">




        <div class="te-dash-layout-17">
            <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="bmID" OnRowDataBound="GridView1_RowDataBound" PageSize="10" ShowHeaderWhenEmpty="True" BorderStyle="Solid" BorderWidth="1" BorderColor="Black">
                <AlternatingRowStyle BackColor="#E9E9E9" />
                <Columns>
                    <asp:TemplateField HeaderText="ACTION" ItemStyle-HorizontalAlign="Center">
                        <ItemTemplate>
                            <asp:LinkButton ID="btnSelect" runat="server" CommandArgument='<%# Eval("bmID") %>' CommandName="Select" CssClass="btn btn-primary btn-xs" ToolTip="Open BM request"><span class="glyphicon glyphicon-folder-open" aria-hidden="true"></span> Select</asp:LinkButton>
                            <%If userData_Position.Text = "TE" Then %>
                            <asp:Label ID="lblSeparator" runat="server" Visible="false" />
                            <asp:LinkButton ID="btnPriority" runat="server" CommandArgument='<%# Eval("bmID") %>' CommandName="Setting" CssClass="btn btn-default btn-xs" ToolTip="BM settings"><span class="glyphicon glyphicon-cog" aria-hidden="true"></span> Settings</asp:LinkButton>
                            <%End If %>
                        </ItemTemplate>
                        <HeaderStyle ForeColor="#F9F9F9" Width="170px" Wrap="False" />
                        <ItemStyle Width="170px" Wrap="False" />
                    </asp:TemplateField>
                    <asp:BoundField DataField="bmID" HeaderText="BMID" />
                    <asp:BoundField DataField="Priority" HeaderText="PRIORITY/ NORMAL" />
                    <%--additional column for thee requested MC Status--%>
                    <asp:BoundField DataField="MCStatus" HeaderText="MC STATUS">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="BMProblem" HeaderText="BM PROBLEM">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="True" />
                    </asp:BoundField>
                    <asp:BoundField DataField="BMStatus" HeaderText="BM STATUS" />
                    <asp:BoundField DataField="EndBMBy" HeaderText="BM Closed By" />
                    <asp:BoundField DataField="Process" HeaderText="PROCESS">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                        <ItemStyle Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="Location" HeaderText="LOCATION">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="False" />
                        <ItemStyle Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="CurrentTE" HeaderText="TE IN-CHARGE">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="OPPosition" HeaderText="LOT CONDITION" />
                    <asp:BoundField DataField="PMCategory" HeaderText="CLASSI FICATION">
                        <HeaderStyle Wrap="True" />
                        <ItemStyle Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="DeviceName" HeaderText="DEVICE NAME">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="LOTNo" HeaderText="LOT NO." Visible="True">
                        <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="TestFlow" HeaderText="PROCESS FLOW" />
                    <asp:BoundField DataField="TestNoNG" HeaderText="NG TEST" />
                    <asp:BoundField DataField="LotNG" HeaderText="NG DATA" />
                    <asp:BoundField DataField="MCType" HeaderText="TESTER TYPE">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="TesterNo" HeaderText="TESTER NO" />
                    <asp:BoundField DataField="Designation" HeaderText="DESIG NATION" />
                    <asp:BoundField DataField="CellLine" HeaderText="CELL LINE" />
                    <asp:BoundField DataField="MCNo" HeaderText="MC NO">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME" Visible="False">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}" : change Headertext from "TIME OF REQUEST" to "OP REQUEST DATE" 6/15/2021 --%>
                    <asp:BoundField DataField="TimeOfRequest" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="OP REQUEST DATE">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="True" />
                    </asp:BoundField>
                    <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}" : Add GL Approved Time as requested by Sir Jayson 6/15/2021 --%>
                    <asp:BoundField DataField="GLConfirmOPReqDate" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="PD GL APP ROVED DATE">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="True" />
                    </asp:BoundField>
                    <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}" : change Headertext from "DATE CONFIRMED" to "TE CONFIRMED DATE" 6/15/2021 --%>
                    <asp:BoundField DataField="StartOfRepair" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="TE CONFI RMED DATE">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="True" />
                    </asp:BoundField>
                    <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}" : change Headertext from "FINISH DATE" to "TE FINISH DATE" 6/15/2021 --%>
                    <asp:BoundField DataField="EndOfRepair" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="TE FINISH DATE">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="True" />
                    </asp:BoundField>
                    <asp:BoundField DataField="RequestedBy" HeaderText="OP IN-CHARGE">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <%--Added this new item as per requested by Sir Jayson 11/23/2021--%>
                    <asp:BoundField DataField="QAction" HeaderText="ACTION TAKEN">
                        <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="BoxNo" HeaderText="BOX NO." />
                    <asp:BoundField DataField="ReqTestNoNG" HeaderText="REQTESTNO NG" />
                    <asp:BoundField DataField="RequestItem" HeaderText="REQUEST ITEM" Visible="False">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="True" />
                    </asp:BoundField>
                    <asp:BoundField DataField="RequestElapsed" HeaderText="ELAPSED TIME" Visible="False">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="GLConfirmOPReqBy" HeaderText="GL CONFIRMED REQUEST BY" Visible="False">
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
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Width="0" Wrap="False" />
                        <ItemStyle Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="BMCaseDefectModeName" HeaderText="DEFECT MODE" Visible="False">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Width="0" Wrap="False" />
                        <ItemStyle Wrap="False" />
                    </asp:BoundField>
                </Columns>
                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                <HeaderStyle Font-Names="Segoe UI" Font-Size="12px" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="false" BackColor="#222222" BorderColor="#666666" BorderStyle="Solid" BorderWidth="2px" ForeColor="White" Font-Bold="True" Height="20px" Width="150px" />
                <PagerSettings Visible="False" />
                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="12px" BorderColor="#666666" BorderStyle="Solid" BorderWidth="2px" />
            </asp:GridView>
        </div>
        <%--    
    <div class='ripple-background'>
  <div class='circle xxlarge shade1'></div>
  <div class='circle xlarge shade2'></div>
  <div class='circle large shade3'></div>
  <div class='circle mediun shade4'></div>
  <div class='circle small shade5'></div>
</div>--%>
    </asp:Panel>
    <asp:Panel ID="pnlGridEmpty" runat="server" CssClass="bm-grid-empty" role="status" Visible="False">
        <span class="glyphicon glyphicon-search" aria-hidden="true"></span>
        <strong>No matching BM requests</strong>
        <span class="bm-grid-empty-message">Try a different search term, date range or filter.</span>
    </asp:Panel>
    <div class="bm-grid-pager">
        <div class="bm-grid-count" role="status" aria-live="polite"><asp:Label ID="lblGridResults" runat="server" /></div>
        <div class="bm-grid-navigation" role="navigation" aria-label="BM table pagination">
            <asp:LinkButton ID="btnGridFirst" runat="server" CssClass="bm-page-link" CommandArgument="First" CausesValidation="False">First</asp:LinkButton>
            <asp:LinkButton ID="btnGridPrevious" runat="server" CssClass="bm-page-link" CommandArgument="Previous" CausesValidation="False">Previous</asp:LinkButton>
            <asp:Repeater ID="rptGridPages" runat="server">
                <ItemTemplate>
                    <asp:LinkButton ID="btnGridPage" runat="server" Text='<%# Convert.ToString(Container.DataItem) %>'
                        CommandArgument='<%# Convert.ToString(Container.DataItem) %>' CommandName="Page" CausesValidation="False"
                        CssClass='<%# If(CInt(Container.DataItem) = GridView1.PageIndex + 1, "bm-page-link is-current", "bm-page-link") %>'
                        Enabled='<%# CInt(Container.DataItem) <> GridView1.PageIndex + 1 %>' />
                </ItemTemplate>
            </asp:Repeater>
            <asp:LinkButton ID="btnGridNext" runat="server" CssClass="bm-page-link" CommandArgument="Next" CausesValidation="False">Next</asp:LinkButton>
            <asp:LinkButton ID="btnGridLast" runat="server" CssClass="bm-page-link" CommandArgument="Last" CausesValidation="False">Last</asp:LinkButton>
        </div>
    </div>

    <asp:Button ID="Button1" runat="server" Text="Button" Style="display: none" />
    <ajaxToolkit:ModalPopupExtender ID="modalPriority" runat="server" PopupControlID="Panel2" BackgroundCssClass="modalBackground" TargetControlID="Button1" CancelControlID="btnDummyClose" />
    <asp:Panel ID="Panel2" runat="server">
        <div class="te-dash-layout-18">
            <table class="te-dash-layout-19">
                <tr>
                    <td class="te-dash-layout-20">
                        <span class="glyphicon glyphicon-question-sign te-dash-layout-21"></span>&nbsp;<strong class="te-dash-layout-21">REQUEST SETTING</strong>
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td>
                        <asp:Label ID="lblID" runat="server" CssClass="css-nocolor" Font-Bold="True"></asp:Label>
                        &nbsp;<asp:Label ID="lblGLInvalidReason" runat="server" Text="Priority: " Font-Bold="True"></asp:Label><asp:RequiredFieldValidator ID="RequiredFieldValidator78" runat="server" ControlToValidate="ddlPriority" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalGLtoPM" InitialValue="0">*</asp:RequiredFieldValidator>
                    </td>
                </tr>
                <tr>
                    <td class="te-dash-layout-22">
                        <asp:DropDownList ID="ddlPriority" runat="server" CssClass="css-combobox100">
                            <asp:ListItem Value="0">Select</asp:ListItem>
                            <asp:ListItem>PRIORITY</asp:ListItem>
                            <asp:ListItem>QUALITY BM</asp:ListItem>
                            <asp:ListItem>INTERNAL TE DEFECT</asp:ListItem>
                        </asp:DropDownList>
                    </td>
                </tr>
                <tr>
                    <td class="te-dash-layout-23">
                        <asp:Button ID="btnSave" runat="server" Text="SAVE" Width="68px" Height="30px" OnClientClick="return DoValidateForm('vgModalGLtoPM');" />

                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
                <tr>
                    <td>
                        <asp:Label ID="Label1" runat="server" CssClass="css-nocolor" Font-Bold="True"></asp:Label>
                        &nbsp;<asp:Label ID="Label2" runat="server" Text="BM Problem: " Font-Bold="True"></asp:Label><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" ControlToValidate="ddlPriority" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalGLtoPM" InitialValue="0">*</asp:RequiredFieldValidator>
                    </td>
                </tr>
                <tr>
                    <td class="te-dash-layout-22">
                        <asp:DropDownList ID="ddlBMProblem" runat="server" CssClass="css-combobox100">
                            <asp:ListItem Value="0">Select</asp:ListItem>
                            <asp:ListItem>TESTER</asp:ListItem>
                            <asp:ListItem>TESTBOX/TESTBOARD</asp:ListItem>
                            <asp:ListItem>OTHERS</asp:ListItem>
                            <asp:ListItem>TESTER/ (TESTBOX/ TESTBOARD)</asp:ListItem>
                            <asp:ListItem>OTHERS, TESTER, TESTBOX/TESTBOARD</asp:ListItem>
                        </asp:DropDownList>
                    </td>
                </tr>
                <tr>
                    <td class="te-dash-layout-23">
                        <asp:Button ID="btnSaveBMProblem" runat="server" Text="SAVE" Width="68px" Height="30px" OnClientClick="return DoValidateForm('vgModalGLtoPM');" />
                        <asp:Button ID="btnDummyClose" runat="server" Text="CANCEL" Width="68px" Height="30px" />
                    </td>
                </tr>
                <tr>
                    <td>&nbsp;</td>
                </tr>
            </table>
            <asp:DropDownList ID="ddlFilter" runat="server" AutoPostBack="True" CssClass="css-combobox80" Visible="false">
            </asp:DropDownList>
            <asp:CheckBox ID="cbIsSpecialDev" runat="server" AutoPostBack="true" Font-Bold="false" Text="SPECIAL DEVICE" Visible="false" />
            <asp:TextBox ID="tbxDeviceName" runat="server" Visible="false" Width="90px"></asp:TextBox>
        </div>
    </asp:Panel>
</asp:Content>


