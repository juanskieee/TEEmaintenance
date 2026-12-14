<%@ Page Title="Dash Board" Language="vb" AutoEventWireup="true" MasterPageFile="~/Site.Master" CodeBehind="TEDashBoard.aspx.vb" Inherits="eMaintenanceSystem.TEDashBoard" %>

<%@ MasterType VirtualPath="~/Site.Master" %>
<%@ Import Namespace="eMaintenanceSystem" %>
<%@ Import Namespace="Microsoft.AspNet.Identity" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>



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
    <style type="text/css">
        .modalBackground {
            height: 100%;
            background-color: #EBEBEB;
            filter: alpha(opacity=70);
            opacity: 0.7;
        }

        .css-nocolor {
            border: none;
            color: #ffffff;
            font-size: 0;
            line-height: 0;
        }


        /*body{
  background: white;
}


.circle{
  position: absolute;
  border-radius: 50%;
  background: blue;
  animation: ripple 15s infinite;
  box-shadow: 0px 0px 1px 0px #508fb9;
}

.small{
  width: 200px;
  height: 200px;
  left: -100px;
  bottom: -100px;
}

.medium{
  width: 400px;
  height: 400px;
  left: -200px;
  bottom: -200px;
}

.large{
  width: 600px;
  height: 600px;
  left: -300px;
  bottom: -300px;
}

.xlarge{
  width: 800px;
  height: 800px;
  left: -400px;
  bottom: -400px;
}

.xxlarge{
  width: 1000px;
  height: 1000px;
  left: -500px;
  bottom: -500px;
}

.shade1{
  opacity: 0.2;
}
.shade2{
  opacity: 0.5;
}

.shade3{
  opacity: 0.7;
}

.shade4{
  opacity: 0.8;
}

.shade5{
  opacity: 0.9;
}

@keyframes ripple{
  0%{
    transform: scale(0.8);
  }
  
  50%{
    transform: scale(1.2);
  }
  
  100%{
    transform: scale(0.8);
  }
}*/
    </style>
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
                <th style="text-align: center; background-color: gainsboro" class="auto-style3" colspan="6"><% %></th>
                <th style="text-align: center; background-color: gainsboro" class="auto-style1" colspan="4">LONG BM</th>
            </tr>
            <tr>


                <td rowspan="2" style="text-align: center; background-color: #B9E9C9; color: red; font-weight: 700">T.O</td>
                <td colspan="2" style="text-align: center; background-color: #B9E9C9; color: red; font-weight: 700">1st Shift</td>
                <td colspan="2" style="text-align: center; background-color: #B9E9C9; color: red; font-weight: 700">2nd Shift</td>
                <td rowspan="2" style="text-align: center; background-color: #B9E9C9; color: red; font-weight: 700">REMAIN</td>

                <td rowspan="2" style="text-align: center; background-color: #ffffff; color: red; font-weight: 700">> 6 Hours</td>
                <td rowspan="2" style="text-align: center; background-color: #ffffff; color: red; font-weight: 700">> 12 Hours</td>
                <td rowspan="2" style="text-align: center; background-color: #ffffff; color: red; font-weight: 700">> 24 Hours</td>
                <td rowspan="2" style="text-align: center; background-color: #ffffff; color: red; font-weight: 700">> 48 Hours</td>
            </tr>
            <tr>


                <td style="text-align: center; background-color: #B9E9C9; font-weight: 700; color: red;" class="auto-style6">IN</td>
                <td style="text-align: center; background-color: #B9E9C9; font-weight: 700; color: red;" class="auto-style6">OUT</td>
                <td style="text-align: center; background-color: #B9E9C9; font-weight: 700; color: red;" class="auto-style6">IN</td>
                <td style="text-align: center; background-color: #B9E9C9; font-weight: 700; color: red;" class="auto-style6">OUT</td>

            </tr>
            <tr>


                <td style="text-align: center; background-color: #B9E9C9; color: red;">
                    <asp:Label ID="lblTO" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #B9E9C9; color: red;">
                    <asp:Label ID="lblIN_1" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #B9E9C9; color: red;">
                    <asp:Label ID="lblOUT_1" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #B9E9C9; color: red;">
                    <asp:Label ID="lblIN_2" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #B9E9C9; color: red;">
                    <asp:Label ID="lblOUT_2" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #B9E9C9; color: red;">
                    <asp:Label ID="lblRemain" runat="server">0</asp:Label></td>

                <td style="text-align: center; background-color: #ffffff; color: red;">
                    <asp:Label ID="lblHrs_1" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #ffffff; color: red;">
                    <asp:Label ID="lblHrs_2" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #ffffff; color: red;">
                    <asp:Label ID="lblHrs_3" runat="server">0</asp:Label></td>
                <td style="text-align: center; background-color: #ffffff; color: red;">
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

    <div style="align-content: center; width: 100%; align-items: center">
        <table style="border: 2px solid black; width: 100%; table-layout: fixed">
            <tr style="height: 80px">
                <td style="height: 22px; width: 16.6667%; background-color: #F6F7C4; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;OP TO GL APPROVAL: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblGLTotal" Text="0" OnClick="lblGLTotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;</td>
                <td style="height: 22px; width: 16.6667%; background-color: #C3BEF0; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;TE RETURN TO GL: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblTEretGL" Text="0" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;</td>
                <td style="height: 22px; width: 16.6667%; background-color: #FF9494; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;TE BM REMAIN:
                    <br />
                    <asp:LinkButton runat="server" ID="lblPMTotal" Text="0" OnClick="lblPMTotal_Click" ForeColor="Black"></asp:LinkButton>
                    &nbsp;
                </td>
                <td style="height: 22px; width: 16.6667%; background-color: #A1EEBD; color: black; font-weight: 600; text-align: center; border: 1px solid Black">&nbsp;TE REPAIR DONE TO GL:
                    <br />
                    <asp:LinkButton runat="server" ID="lblPMPETotal" Text="0" OnClick="lblPMPETotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;
                </td>
                <td style="background-color: #7BD3EA; color: black; font-weight: 600; text-align: center; height: 22px; width: 16.6667%; border: 1px solid Black">ACCREDITOR RETURNED TO TE:<br />
                    <asp:LinkButton runat="server" ID="lblRettoTETotal" Text="0" OnClick="lblRettoTETotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;
                </td>

                <td style="background-color: #F6D6D6; color: black; font-weight: 600; text-align: center; height: 22px; width: 16.6667%; border: 1px solid Black">&nbsp;TE RETURNED TO ACCREDITOR: &nbsp;<br />
                    <asp:LinkButton runat="server" ID="lblRettoAccTotal" Text="0" OnClick="lblRettoAccTotal_Click" ForeColor="Black"> </asp:LinkButton>
                    &nbsp;
                </td>
            </tr>
        </table>
    </div>




    <style type="text/css">
        input[type=”text”] {
            max-width: 1000px;
        }

        .css-input10 {
            padding: 1px;
            border: thin solid #ccc;
            width: 10%;
        }

        .css-input20 {
            padding: 1px;
            border: thin solid #ccc;
            width: 20%;
        }

        .css-input50 {
            padding: 1px;
            border: thin solid #ccc;
            width: 50%;
        }

        .css-input60 {
            padding: 1px;
            border: thin solid #ccc;
            width: 60%;
        }

        .css-input70 {
            padding: 1px;
            border: thin solid #ccc;
            width: 70%;
        }

        .css-input80 {
            padding: 1px;
            border: thin solid #ccc;
            width: 80%;
        }

        .css-input90 {
            padding: 1px;
            border: thin solid #ccc;
            width: 90%;
        }

        .css-input100 {
            padding: 1px;
            border: thin solid #ccc;
            width: 100%;
        }

        .css-combobox20 {
            padding: 1px;
            border: thin solid #ccc;
            width: 20%;
        }

        .css-combobox40 {
            padding: 1px;
            border: thin solid #ccc;
            width: 40%;
        }

        .css-combobox50 {
            padding: 1px;
            border: thin solid #ccc;
            width: 50%;
        }

        .css-combobox80 {
            padding: 1px;
            border: thin solid #ccc;
            width: 80%;
        }

        .css-combobox100 {
            padding: 1px;
            border: thin solid #ccc;
            width: 100%;
        }

        .css-textarea100 {
            padding: 1px;
            border: thin solid #ccc;
            width: 100%;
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

        .auto-style1 {
            height: 25px;
            width: 400px;
        }

        .auto-style3 {
            height: 25px;
            width: 300px;
        }

        .tablecenter {
            margin-left: auto;
            margin-right: auto;
        }

        .auto-style6 {
            height: 21px;
        }

        .auto-style7 {
            margin-bottom: 0;
        }
        .bm-grid-table { margin-top: 12px; }
        .bm-grid-table .table { margin-bottom: 0; }
        .bm-grid-empty { padding: 40px 16px; text-align: center; color: #555; border: 1px solid #ddd; border-top: 0; background: #fafafa; }
        .bm-grid-empty .glyphicon { display: block; font-size: 24px; color: #666; margin-bottom: 12px; }
        .bm-grid-empty strong { display: block; font-size: 14px; color: #222; }
        .bm-grid-empty .bm-grid-empty-message { display: block; margin-top: 6px; }
        .bm-grid-pager { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 12px; margin: 12px 0 20px; padding: 10px 12px; border: 1px solid #ddd; border-radius: 4px; background: #fff; color: #444; }
        .bm-grid-page-size { display: flex; align-items: center; gap: 8px; }
        .bm-grid-page-size label { margin: 0; font-weight: normal; }
        .bm-grid-page-size select { width: auto; min-width: 72px; }
        .bm-grid-count { flex: 1; text-align: center; }
        .bm-grid-navigation { display: flex; flex-wrap: wrap; align-items: center; justify-content: flex-end; gap: 4px; }
        .bm-page-link { display: inline-block; min-width: 30px; padding: 5px 9px; border: 1px solid #ccc; border-radius: 3px; color: #333; background: #fff; text-align: center; text-decoration: none; }
        .bm-page-link:hover, .bm-page-link:focus { background: #f2f2f2; color: #222; text-decoration: none; }
        .bm-page-link.is-current { background: #222; color: #fff; border-color: #222; }
        .bm-page-link.aspNetDisabled, .bm-page-link[disabled] { opacity: .45; cursor: default; pointer-events: none; }
        .bm-page-link.is-current.aspNetDisabled, .bm-page-link.is-current[disabled] { opacity: 1; }
        @media (max-width: 767px) {
            .bm-grid-count { flex: 0 0 100%; order: 3; }
            .bm-grid-navigation { justify-content: flex-start; }
        }
    </style>

    <div>
        <div style="height: 10px">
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




        <div style="text-align: left">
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
        <div class="bm-grid-page-size">
            <asp:Label runat="server" AssociatedControlID="ddlPageSize" Text="Entries per page" />
            <asp:DropDownList ID="ddlPageSize" runat="server" CssClass="form-control input-sm" AutoPostBack="True" CausesValidation="False">
                <asp:ListItem Value="10" Selected="True">10</asp:ListItem>
                <asp:ListItem Value="50">50</asp:ListItem>
                <asp:ListItem Value="100">100</asp:ListItem>
            </asp:DropDownList>
        </div>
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
        <div style="width: 400px; height: 250px; padding: 2px 2px 2px 2px; background-color: lightgray">
            <table style="width: 100%">
                <tr>
                    <td style="height: 35px; background-color: black; padding: 1px 7px 1px 4px">
                        <span class="glyphicon glyphicon-question-sign" style="color: white"></span>&nbsp;<strong style="color: white">REQUEST SETTING</strong>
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
                    <td style="vertical-align: middle; padding: 1px 7px 1px 4px">
                        <asp:DropDownList ID="ddlPriority" runat="server" CssClass="css-combobox100">
                            <asp:ListItem Value="0">Select</asp:ListItem>
                            <asp:ListItem>PRIORITY</asp:ListItem>
                            <asp:ListItem>QUALITY BM</asp:ListItem>
                            <asp:ListItem>INTERNAL TE DEFECT</asp:ListItem>
                        </asp:DropDownList>
                    </td>
                </tr>
                <tr>
                    <td style="text-align: center">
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
                    <td style="vertical-align: middle; padding: 1px 7px 1px 4px">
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
                    <td style="text-align: center">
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


