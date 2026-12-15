<%@ Page Title="TE Home Dash Board" Language="VB" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Default_TE.aspx.vb" Inherits="eMaintenanceSystem._Default_TE" %>
<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server" DefaultButton="btnFind">
    <style type="text/css">
        .bm-grid-table { margin-top: 12px; }
        .bm-grid-table .table { margin-bottom: 0; }
        .bm-grid-empty { padding: 40px 16px; text-align: center; color: #555; border: 1px solid #ddd; border-top: 0; background: #fafafa; }
        .bm-grid-empty .glyphicon { display: block; font-size: 24px; color: #666; margin-bottom: 12px; }
        .bm-grid-empty strong { display: block; font-size: 14px; color: #222; }
        .bm-grid-empty .bm-grid-empty-message { display: block; margin-top: 6px; }
        .bm-grid-pager { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; margin: 12px 0 20px; padding: 10px 12px; border: 1px solid #ddd; border-radius: 4px; background: #fff; color: #444; }
        .bm-grid-page-size { min-width: 72px; }
        .bm-grid-count { flex: 1; text-align: left; }
        .bm-grid-navigation { display: flex; flex-wrap: wrap; align-items: center; justify-content: flex-end; gap: 4px; }
        .bm-page-link { display: inline-block; min-width: 30px; padding: 5px 9px; border: 1px solid #ccc; border-radius: 3px; color: #333; background: #fff; text-align: center; text-decoration: none; }
        .bm-page-link:hover, .bm-page-link:focus { background: #f2f2f2; color: #222; text-decoration: none; }
        .bm-page-link.is-current { background: #222; color: #fff; border-color: #222; }
        .bm-page-link.aspNetDisabled, .bm-page-link[disabled] { opacity: .45; cursor: default; pointer-events: none; }
        .bm-page-link.is-current.aspNetDisabled, .bm-page-link.is-current[disabled] { opacity: 1; }
        @media (max-width: 767px) {
            .bm-grid-count { flex: 0 0 100%; }
            .bm-grid-navigation { margin-left: auto; }
        }
    </style>
    <asp:Timer ID="tmrRefrehData" runat="server" OnTick="tmrRefrehData_Tick" Interval="300000" />
    <asp:Button ID="HiddenButton" Style="display: none;" OnClientClick="return false;" runat="server" Text="Button" />
    <h2><b><%: Title %></b></h2>
    <div class="clearfix">
        <p>You can view an overview of all locations and processes.</p>
    </div>
    <table style="border: 2px solid black; width: 100%; table-layout: fixed; margin-bottom: 10px;">
            <tr style="height: 80px">
                <td style="height: 22px; width: 16.6667%; background-color: #F6F7C4; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;OP TO GL APPROVAL: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblGLTotal" Text="0" ForeColor="Black" CommandArgument="0" OnClick="CardStatus_Click" CausesValidation="False" />
                    &nbsp;</td>
                <td style="height: 22px; width: 16.6667%; background-color: #C3BEF0; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;TE RETURN TO GL: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblTEretGL" Text="0" ForeColor="Black" CommandArgument="1" OnClick="CardStatus_Click" CausesValidation="False" />
                    &nbsp;</td>
                <td style="height: 22px; width: 16.6667%; background-color: #FF9494; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;TE BM REMAIN:
                    <br />
                    <asp:LinkButton runat="server" ID="lblPMTotal" Text="0" ForeColor="Black" CommandArgument="2" OnClick="CardStatus_Click" CausesValidation="False" />
                    &nbsp;
                </td>
                <td style="height: 22px; width: 16.6667%; background-color: #A1EEBD; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;TE REPAIR DONE TO GL:
                    <br />
                    <asp:LinkButton runat="server" ID="lblPMPETotal" Text="0" ForeColor="Black" CommandArgument="3" OnClick="CardStatus_Click" CausesValidation="False" />
                    &nbsp;
                </td>
                <td style="background-color: #7BD3EA; color: black; font-weight: 600; text-align: center; height: 22px; width: 16.6667%; border: 1px solid Black">ACCREDITOR RETURNED TO TE:<br />
                    <asp:LinkButton runat="server" ID="lblRettoTETotal" Text="0" ForeColor="Black" CommandArgument="4" OnClick="CardStatus_Click" CausesValidation="False" />
                    &nbsp;
                </td>

                <td style="background-color: #F6D6D6; color: black; font-weight: 600; text-align: center; height: 22px; width: 16.6667%; border: 1px solid Black">&nbsp;TE RETURNED TO ACCREDITOR: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblRettoAccTotal" Text="0" ForeColor="Black" CommandArgument="5" OnClick="CardStatus_Click" CausesValidation="False" />
                    &nbsp;
                </td>
            </tr>
        </table>
    <div style="overflow-x: auto;">
    <table class="table table-condensed" style="margin-bottom: 0;">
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
    </div>
    <asp:Label ID="lblFilterError" runat="server" CssClass="text-danger" EnableViewState="False" />
    <asp:Panel ID="Panel1" runat="server" CssClass="bm-grid-table" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center" DefaultButton="HiddenButton">
        <div style="text-align: left">
            <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="bmID" PageSize="10" ShowHeaderWhenEmpty="True" BorderStyle="Solid" BorderWidth="1" BorderColor="Black">
                <AlternatingRowStyle BackColor="#E9E9E9" />
                <Columns>
                    <asp:HyperLinkField DataTextField="bmID" HeaderText="BMID" DataNavigateUrlFields="bmID" DataNavigateUrlFormatString="~/Process/TE/eRequest.aspx?recID={0}" />
                    <asp:BoundField DataField="Priority" HeaderText="PRIORITY/ NORMAL" />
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
                    <asp:BoundField DataField="TimeOfRequest" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="OP REQUEST DATE">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="True" />
                    </asp:BoundField>
                    <asp:BoundField DataField="GLConfirmOPReqDate" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="PD GL APP ROVED DATE">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="True" />
                    </asp:BoundField>
                    <asp:BoundField DataField="StartOfRepair" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="TE CONFI RMED DATE">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="True" />
                    </asp:BoundField>
                    <asp:BoundField DataField="EndOfRepair" DataFormatString="{0:MM-dd-yyyy HH:mm}" HeaderText="TE FINISH DATE">
                        <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                        <ItemStyle Wrap="True" />
                    </asp:BoundField>
                    <asp:BoundField DataField="RequestedBy" HeaderText="OP IN-CHARGE">
                        <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="QAction" HeaderText="ACTION TAKEN">
                        <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                        <ItemStyle HorizontalAlign="Center" Wrap="False" />
                    </asp:BoundField>
                    <asp:BoundField DataField="BoxNo" HeaderText="BOX NO." />
                    <asp:BoundField DataField="ReqTestNoNG" HeaderText="REQTESTNO NG" />
                </Columns>
                <EditRowStyle HorizontalAlign="Center" VerticalAlign="Middle" />
                <HeaderStyle Font-Names="Segoe UI" Font-Size="12px" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="false" BackColor="#222222" BorderColor="#666666" BorderStyle="Solid" BorderWidth="2px" ForeColor="White" Font-Bold="True" Height="20px" Width="150px" />
                <PagerSettings Visible="False" />
                <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="12px" BorderColor="#666666" BorderStyle="Solid" BorderWidth="2px" />
            </asp:GridView>
        </div>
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
</asp:Content>
