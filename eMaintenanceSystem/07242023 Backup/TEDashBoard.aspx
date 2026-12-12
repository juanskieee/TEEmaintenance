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
        .modalBackground 
        {
            height:100%;
            background-color:#EBEBEB;
            filter:alpha(opacity=70);
            opacity:0.7;
        }
        .css-nocolor {
            border: none;
            color: #ffffff;
            font-size: 0;
            line-height: 0;
        }

    </style>
    <h2><asp:Label id="userData_Position" runat="server" /> <%: " " + Title %> </h2>
    <p>You're under <asp:Label id="userData_Location" runat="server" /> <asp:Label id="userData_Process" runat="server" /> Process | <strong>TE REQUEST</strong>.     &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<asp:Button ID="btnRefreshStats" runat="server" Text="Refresh Data" style="height:48px" Visible="false" OnClick="btnRefreshStats_Click"/>&nbsp;&nbsp;
        <asp:Timer ID="tmrRefreshStats" runat="server" Interval="300000" OnTick="tmrRefreshStats_Tick" Enabled="False">
        </asp:Timer>
    </p>

    <div>
        <table id="TETableRequestCount" runat="server" class="tablecenter" border="1">
            <tr><th style="text-align:center; background-color:gainsboro" class="auto-style3" colspan="6">FT PROCESS</th>
                <th style="text-align:center; background-color:gainsboro" class="auto-style3" colspan="6" >FL PROCESS</th>
                <th style="text-align:center; background-color:gainsboro" class="auto-style1" colspan="4">LONG BM</th>
            </tr>
            <tr>
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 " rowspan="2">T.O</td>                
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 " colspan="2">1st Shift</td>                
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 " colspan="2">2nd Shift</td>
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 " rowspan="2">REMAIN</td>

                <td rowspan="2" style="text-align:center; background-color:cornflowerblue; color:red; font-weight:700 ">T.O</td>                
                <td colspan="2" style="text-align:center; background-color:cornflowerblue; color:red; font-weight:700 ">1st Shift</td>                
                <td colspan="2" style="text-align:center; background-color:cornflowerblue; color:red; font-weight:700 ">2nd Shift</td>                
                <td rowspan="2" style="text-align:center; background-color:cornflowerblue; color:red; font-weight:700 ">REMAIN</td>                
                
                <td rowspan="2" style="text-align:center; background-color:#ffffff; color:red; font-weight:700 ">> 5 Hours</td>                
                <td rowspan="2" style="text-align:center; background-color:#ffffff; color:red; font-weight:700 ">> 10 Hours</td>                
                <td rowspan="2" style="text-align:center; background-color:#ffffff; color:red; font-weight:700 ">> 24 Hours</td>                
                <td rowspan="2" style="text-align:center; background-color:#ffffff; color:red; font-weight:700 ">> 48 Hours</td>
            </tr>
            <tr>
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 ">IN</td>
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 ">OUT</td>
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 ">IN</td>
                <td style="text-align:center; background-color:#24d795; color:red; font-weight:700 ">OUT</td>
                
                <td style="text-align:center; background-color:cornflowerblue; font-weight:700; color:red; ">IN</td>
                <td style="text-align:center; background-color:cornflowerblue; font-weight:700; color:red; ">OUT</td>
                <td style="text-align:center; background-color:cornflowerblue; font-weight:700; color:red; ">IN</td>
                <td style="text-align:center; background-color:cornflowerblue; font-weight:700; color:red; ">OUT</td>

            </tr>
            <tr>
                <td style="text-align:center; background-color:#24d795; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#24d795; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#24d795; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#24d795; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#24d795; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#24d795; color:red; "><asp:Label runat="server">0</asp:Label></td>

                <td style="text-align:center; background-color:cornflowerblue; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:cornflowerblue; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:cornflowerblue; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:cornflowerblue; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:cornflowerblue; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:cornflowerblue; color:red; "><asp:Label runat="server">0</asp:Label></td>
                
                <td style="text-align:center; background-color:#ffffff; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#ffffff; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#ffffff; color:red; "><asp:Label runat="server">0</asp:Label></td>
                <td style="text-align:center; background-color:#ffffff; color:red; "><asp:Label runat="server">0</asp:Label></td>
            
            </tr>

        </table>
    </div>

    <div>
        <table><tr><td>&nbsp</td></tr></table>
    </div>

    <div style="align-content:center;width:100%; align-items:center">
        <table>            
            <tr>
               <td>
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
               </td>
               <td>
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
               </td>
               <td>
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
                   &nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp&nbsp
               </td>

               <td  style="background-color: cornflowerblue; color:black; font-weight:600; text-align:center;" class="auto-style5">
                   &nbsp;ACCREDITOR RETURNED TO TE: &nbsp;<asp:LinkButton runat="server" ID="lblRettoTETotal" Text="0" OnClick="lblRettoTETotal_Click" ForeColor="Black"> </asp:LinkButton> &nbsp;
               </td>
                <td>&nbsp</td>
               <td  style="background-color: #ae7c15; color:black; font-weight:600; text-align:center;" class="auto-style4">
                   &nbsp;TE RETURNED TO ACCREDITOR: &nbsp;<asp:LinkButton runat="server" ID="lblRettoAccTotal" Text="0" OnClick="lblRettoAccTotal_Click" ForeColor="Black"> </asp:LinkButton> &nbsp;
               </td>
            </tr>
        </table>
    </div>

    <div>
       <table>
           <tr><td style="font-weight:800">TE ANDON: </td><td>&nbsp;</td><td><asp:LinkButton runat="server" ID="lblPMAndonCount" Text="0" OnClick="lblPMAndonCount_Click" ForeColor="Red" Font-Bold="true"></asp:LinkButton>  </td></tr>
           
       </table>
    </div>
    <div style="align-content:center;width:100%; align-items:center">
        <table>
            <tr>
                <td style="height:22px; background-color: yellow; color:black; font-weight:600; text-align:center;">
                    &nbsp;OP TO GL APPROVAL: &nbsp;<asp:LinkButton runat="server" ID="lblGLTotal" Text="0" OnClick="lblGLTotal_Click" ForeColor="Black"> </asp:LinkButton> &nbsp;</td>
                <td>&nbsp;</td>
                <td style="height:22px; background-color: #ff008d; color:black; font-weight:600; text-align:center;">
                    &nbsp;TE RETURN TO GL: &nbsp;<asp:LinkButton runat="server" ID="lblTEretGL" Text="0" ForeColor="Black"> </asp:LinkButton> &nbsp;</td>
                <td>&nbsp;</td>
                <td style="height:22px; background-color:red; color:white; font-weight:600; text-align:center;">
                    &nbsp;TE BM REMAIN: <asp:LinkButton runat="server" ID="lblPMTotal" Text="0" OnClick="lblPMTotal_Click" ForeColor="White"></asp:LinkButton> &nbsp;
                </td>
                <td>&nbsp;</td>
                <td  style="height:22px; width:200px; background-color: lawngreen; color:black; font-weight:600; text-align:center;">
                    &nbsp;TE REPAIR DONE TO GL APPROVAL: <asp:LinkButton runat="server" ID="lblPMPETotal" Text="0" OnClick="lblPMPETotal_Click" ForeColor="Black"> </asp:LinkButton> &nbsp;
                </td>               
               <td>&nbsp;</td>
                <td>&nbsp;<asp:HiddenField runat="server" Value="0" id="initSqlSearchCrit"/><asp:HiddenField runat="server" Value="" id="hfSearchCrit"/><asp:HiddenField runat="server" Value="" id="HiddenField1"/></td>
                <td style="width:15px">&nbsp;</td>
                <td style="width:150px;">
                    <asp:TextBox runat="server" Visible="false" ID="tbxDeviceName" Width="90px"></asp:TextBox> <br/>
                    <asp:CheckBox ID="cbIsSpecialDev" runat="server" Visible="false" Text="SPECIAL DEVICE" Font-Bold="false" AutoPostBack="true" OnCheckedChanged="cbIsSpecialDev_CheckedChanged"/>
                </td>
                <td style="width:15px">&nbsp;</td>
                <td>Search:</td>
                <td></td>
                <td><asp:TextBox runat="server" ID="tbxSearch" CssClass="css-input100"/><br />
                    <asp:DropDownList ID="ddlFilter" runat="server" Visible="false" CssClass="css-combobox80" AutoPostBack="True">
                
                    </asp:DropDownList>
                </td>
                <td></td>
                <td><asp:Button runat="server" ID="btnFind" Text="FIND BM" OnClick="btnFind_Click"/>&nbsp;<asp:Button ID="btnExportMHExcel" runat="server" Text="Download Raw Data"/> </td>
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
        
        .auto-style4 {
            height: 22px;
            width: 138px;
        }
        .auto-style5 {
            height: 22px;
            width: 159px;
        }
        
    </style>

        <script>
                CallBlink("lblGLTotal")
                function Blink(controlId) {
                        var control = document.getElementById(controlId);
                        control.style.backgroundColor = control.style.backgroundColor == 'red' ? 'blue' : 'red';
                }
 
                function CallBlink(controlId) {
                        setInterval(function() { Blink(controlId); }, 500);
                }
             
        </script>
    <div>

        </div>
        <div style="text-align:right; margin-bottom:1px" class="nav-justified"><asp:Button ID="HiddenButton" style="display:none;" OnClientClick="return false;" runat="server" Text="Button"></asp:Button>
            <%if userData_Position.Text = "TE" Then %>
            Process: <asp:DropDownList ID="ddlProcID" runat="server" Visible="True" AutoPostBack="True">
                <asp:ListItem>ALL</asp:ListItem>
                <asp:ListItem Value="FL">FL</asp:ListItem>
                <asp:ListItem Value="FT">FT</asp:ListItem>
                <asp:ListItem Value="TP">TP</asp:ListItem>
                <asp:ListItem Value="CSP">CSP</asp:ListItem>
                <asp:ListItem Value="EDS">EDS</asp:ListItem>
            </asp:DropDownList>&nbsp;
            <%End If %>
            <%If userData_Position.Text = "TE" Then %>
            LOCATION: <asp:DropDownList ID="ddlLocID" runat="server" Visible="True" AutoPostBack="True">
                <asp:ListItem>All Location</asp:ListItem>
                <asp:ListItem Value="LSI1-2F">LSI1</asp:ListItem>
                <asp:ListItem>LSI2-1F</asp:ListItem>
                <asp:ListItem>LSI2-2F</asp:ListItem>
                <asp:ListItem>LSI2-3F</asp:ListItem>
                <asp:ListItem Value="LSI3-2F">MAPX</asp:ListItem>
                <asp:ListItem Value="LSI3-CSP">LSI3-CSP</asp:ListItem>
                <asp:ListItem Value="LSI3-EDS">LSI3-EDS</asp:ListItem>
            </asp:DropDownList>
            <% end if %>
    &nbsp;DATE FROM:<asp:TextBox runat="server" ID="tbxDateFrom" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateFrom_TextChanged"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxDateFrom" />
    &nbsp; TO
            <asp:TextBox ID="tbxDateTo" runat="server" onkeydown="return false" onpaste="return false" AutoPostBack="True" OnTextChanged="tbxDateTo_TextChanged"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxDateTo" />
    &nbsp; 
            BM STATUS:
            <asp:DropDownList ID="ddlStatus" runat="server" CssClass="css-combobox10" AutoPostBack="True">
                
            </asp:DropDownList>
            &nbsp;
            
        </div>
    <asp:Panel ID="Panel1" runat="server" ScrollBars="Horizontal" Width="100%" HorizontalAlign="Center" DefaultButton="HiddenButton">
        
        
    
    
    <div style="text-align: left">
        <asp:GridView ID="GridView1" runat="server" AllowPaging="True" AutoGenerateColumns="False" CssClass="table table-striped table-bordered table-hover" DataKeyNames="bmID" Style="margin-right: 0px" OnPageIndexChanging="GridView1_PageIndexChanging" OnRowDataBound="GridView1_RowDataBound" PageSize="1000">
            <Columns>
                <asp:TemplateField ItemStyle-HorizontalAlign="Center" HeaderText="--------------------------" HeaderStyle-ForeColor="#f9f9f9">
                    <ItemTemplate>
                        <asp:LinkButton ID="btnSelect" runat="server" Text ="Select"  CommandName="Select" CommandArgument='<%# Eval("bmID") %>'>Select</asp:LinkButton>
                        <%If userData_Position.Text = "TE" Then %> <asp:Label ID="lblSeparator" runat="server" Text=" | " ForeColor="Gray" /><asp:LinkButton ID="btnPriority" runat="server" Text ="Option" CommandName="Setting" CommandArgument='<%# Eval("bmID") %>'>Setting</asp:LinkButton> <%End If %>
                    </ItemTemplate>
                    <HeaderStyle ForeColor="#F9F9F9" />
                    <ItemStyle/>

                </asp:TemplateField>
                <asp:BoundField DataField="Priority" HeaderText="PRIORITY/ NORMAL" />
                <%--additional column for thee requested MC Status--%> 
                <asp:BoundField DataField="MCStatus" HeaderText="MC STATUS">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                <ItemStyle Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="BMProblem" HeaderText="BM PROBLEM" >
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                <ItemStyle Wrap="True" />
                </asp:BoundField>
                <asp:BoundField DataField="BMStatus" HeaderText="BM STATUS">
                </asp:BoundField>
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
                <asp:BoundField DataField="PkgName" HeaderText="PACKAGE NAME" >
                    <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="DeviceName" HeaderText="DEVICE NAME" >
                    <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="LOTNo" HeaderText="LOT NO." Visible="True">
                <HeaderStyle HorizontalAlign="Center" Wrap="False" />
                <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                <asp:BoundField DataField="TestFlow" HeaderText="PROCESS FLOW"/>
                <asp:BoundField DataField="TestNoNG" HeaderText="NG TEST">
                </asp:BoundField>
                <asp:BoundField DataField="LotNG" HeaderText="NG DATA" />                
                <asp:BoundField DataField="MCType" HeaderText="TESTER TYPE">
                    <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                    <ItemStyle HorizontalAlign="Center" Wrap="False" />
                </asp:BoundField>
                    <asp:BoundField DataField="TesterNo" HeaderText="TESTER NO">
                </asp:BoundField>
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
                <asp:BoundField DataField="TimeOfRequest" HeaderText="OP REQUEST DATE" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle HorizontalAlign="Center" Wrap="True" />
                <ItemStyle HorizontalAlign="Center" Wrap="True" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}" : Add GL Approved Time as requested by Sir Jayson 6/15/2021 --%>
                <asp:BoundField DataField="GLConfirmOPReqDate" HeaderText="PD GL APP ROVED DATE" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                <ItemStyle Wrap="True" />                
                </asp:BoundField> 
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}" : change Headertext from "DATE CONFIRMED" to "TE CONFIRMED DATE" 6/15/2021 --%>
                <asp:BoundField DataField="StartOfRepair" HeaderText="TE CONFI RMED DATE" DataFormatString="{0:MM-dd-yyyy HH:mm}">
                <HeaderStyle HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" />
                <ItemStyle Wrap="True" />
                </asp:BoundField>
                <%--change of format of date from MM/dd/yyyy 10/14/2020  DataFormatString="{0:HH:mm}" : change Headertext from "FINISH DATE" to "TE FINISH DATE" 6/15/2021 --%>
                <asp:BoundField DataField="EndOfRepair" HeaderText="TE FINISH DATE" DataFormatString="{0:MM-dd-yyyy HH:mm}">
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
            <HeaderStyle Font-Names="Segoe UI" Font-Size="X-Small" HorizontalAlign="Center" VerticalAlign="Middle" Wrap="True" CssClass="headerClass" />
            <PagerStyle Font-Names="Segoe UI Black" Font-Size="Large" VerticalAlign="Middle" />
            <RowStyle HorizontalAlign="Center" VerticalAlign="Middle" Font-Names="Segoe UI" Font-Size="X-Small" />
        </asp:GridView>
    </div>
    
    </asp:Panel>
    
    <asp:Button ID="Button1" runat="server" Text="Button" style="display: none"/>
    <ajaxToolkit:ModalPopupExtender ID="modalPriority" runat="server" PopupControlID="Panel2" BackgroundCssClass="modalBackground" TargetControlID="Button1" CancelControlID="btnDummyClose"/>
    <asp:Panel ID="Panel2" runat="server">
		<div style="width:400px;height:250px;padding: 2px 2px 2px 2px; background-color:lightgray">
            <table style="width:100%">
                <tr>
                    <td style="height:35px; background-color:black; padding: 1px 7px 1px 4px">
                        <span class="glyphicon glyphicon-question-sign" style="color:white"></span>&nbsp;<strong style="color: white">REQUEST SETTING</strong>
                    </td>
                </tr>                
                <tr><td>&nbsp;</td></tr>
                <tr>
                    <td>
                    <asp:Label ID="lblID" runat="server" CssClass="css-nocolor" Font-Bold="True"></asp:Label>
                    &nbsp;<asp:Label ID="lblGLInvalidReason" runat="server" Text="Priority: " Font-Bold="True"></asp:Label><asp:RequiredFieldValidator ID="RequiredFieldValidator78" runat="server" ControlToValidate="ddlPriority" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalGLtoPM" InitialValue="0">*</asp:RequiredFieldValidator>
                    </td>
                </tr>
                <tr>
                    <td style="vertical-align:middle; padding: 1px 7px 1px 4px">
                        <asp:DropDownList ID="ddlPriority" runat="server" CssClass="css-combobox100">
                            <asp:ListItem Value="0">Select</asp:ListItem>
                            <asp:ListItem>PRIORITY</asp:ListItem>
                            <asp:ListItem>QUALITY BM</asp:ListItem>
                        </asp:DropDownList>
                    </td>
                </tr>
                <tr>
                    <td style="text-align:center">
                        <asp:Button ID="btnSave" runat="server" Text="SAVE" Width="68px" Height="30px" onclientclick="return DoValidateForm('vgModalGLtoPM');"/>

                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>    
                <tr>
                    <td>
                    <asp:Label ID="Label1" runat="server" CssClass="css-nocolor" Font-Bold="True"></asp:Label>
                    &nbsp;<asp:Label ID="Label2" runat="server" Text="BM Problem: " Font-Bold="True"></asp:Label><asp:RequiredFieldValidator ID="RequiredFieldValidator1" runat="server" ControlToValidate="ddlPriority" ErrorMessage="* Field is Empty" ForeColor="Red" SetFocusOnError="True" ValidationGroup="vgModalGLtoPM" InitialValue="0">*</asp:RequiredFieldValidator>
                    </td>
                </tr>
                <tr>
                    <td style="vertical-align:middle; padding: 1px 7px 1px 4px">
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
                    <td style="text-align:center">
                        <asp:Button ID="btnSaveBMProblem" runat="server" Text="SAVE" Width="68px" Height="30px" onclientclick="return DoValidateForm('vgModalGLtoPM');"/>
                        <asp:Button ID="btnDummyClose" runat="server" Text="CANCEL" Width="68px" Height="30px"/>
                    </td>
                </tr>
                <tr><td>&nbsp;</td></tr>
            </table>
        </div>
	</asp:Panel>
</asp:Content>


