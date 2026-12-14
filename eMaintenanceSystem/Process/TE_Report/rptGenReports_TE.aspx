<%@ Page Title="MTTR Report" Language="vb" AutoEventWireup="false" MasterPageFile="~/Site.Master" CodeBehind="rptGenReports_TE.aspx.vb" Inherits="eMaintenanceSystem.Report_TE" %>

<%@ Register Assembly="System.Web.DataVisualization, Version=4.0.0.0, Culture=neutral, PublicKeyToken=31bf3856ad364e35" Namespace="System.Web.UI.DataVisualization.Charting" TagPrefix="asp" %>
<%@ Register Assembly="AjaxControlToolkit" Namespace="AjaxControlToolkit" TagPrefix="ajaxToolkit" %>

<asp:Content ID="PageStylesContent" ContentPlaceHolderID="PageStyles" runat="server">
    <link rel="stylesheet" href="<%: ResolveUrl("~/Assets/CSS/pages/reports.css") %>" />
</asp:Content>

<asp:Content ID="BodyContent" ContentPlaceHolderID="MainContent" runat="server">
    
    <h2><asp:Label id="userData_Position" runat="server" />Generate Reports</h2>
    <p>Your are under <asp:Label id="userData_Location" runat="server" /> <asp:Label id="userData_Process" runat="server" /> Process.</p>
<br/>

<div>
    <div class="loading">
        <img src="<%: ResolveUrl("~/Assets/Images/loading.gif") %>" alt="" />
    </div>
    <script type="text/javascript" src="/Assets/JS/jquery.min.js"></script>
    <script type="text/javascript">
        function ShowProgress() {
            setTimeout(function () {
                var modal = $('<div />');
                modal.addClass("modal");
                $('body').append(modal);
                var loading = $(".loading");
                loading.show();
                var top = Math.max($(window).height() / 2 - loading[0].offsetHeight / 2, 0);
                var left = Math.max($(window).width() / 2 - loading[0].offsetWidth / 2, 0);
                loading.css({ top: top, left: left });
            }, 200);
        }

        
    </script>   
    <%--<table>
        <tr>
            <td>GENERATE CONTROL INDECES: &nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;<asp:Button runat="server" ID="btnDLoadGenRPT" text="Download Reports" OnClick="btnDLoadGenRPT_Click"/></td>
        </tr>
    </table>
    <br />
    <hr />
    <br />--%>
    <div class="ems-visibility-hidden">
        <asp:DropDownList runat="server" ID="ddlPMEE" Visible="False">
            <asp:ListItem Value="PM" Selected="True">PM</asp:ListItem>
            <asp:ListItem Value="EE">EE</asp:ListItem>
        </asp:DropDownList>
    &nbsp;<asp:CheckBox ID="cbIsINSPNPMRelated" runat="server" Text="INSPN PM Realated BM" Enabled="false" Visible="False"/><%-- &nbsp; | &nbsp; 
        Long Time BM: --%><asp:DropDownList runat="server" ID="ddlLBMVar" Visible="False">
            <asp:ListItem Value="60">1 Hour</asp:ListItem>
            <asp:ListItem Value="120">2 Hours</asp:ListItem>
            <asp:ListItem Value="180">3 Hours</asp:ListItem>
            <asp:ListItem Value="240">4 Hours</asp:ListItem>
            <asp:ListItem Value="300">5 Hours</asp:ListItem>
            <asp:ListItem Value="360">6 Hours</asp:ListItem>
            <asp:ListItem Value="420">7 Hours</asp:ListItem>
            <asp:ListItem Value="480">8 Hours</asp:ListItem>
            <asp:ListItem Value="540">9 Hours</asp:ListItem>
            <asp:ListItem Value="600" Selected="True">10 Hours</asp:ListItem>
        </asp:DropDownList>
    </div>
        <table>
         <tr>
            <td class="ems-height-35 ems-width-100">
                Process:
            </td>
            <td>
                <asp:DropDownList runat="server" ID="ddlProc" CssClass="form-control ems-width-100-pct ems-height-32">
                    <asp:ListItem Value="5">ALL</asp:ListItem>
                    <asp:ListItem Value="6">FL</asp:ListItem>
                    <asp:ListItem Value="7">FT</asp:ListItem>
                    <asp:ListItem Value="8">TP</asp:ListItem>
                    <asp:ListItem Value="9">EDS</asp:ListItem>
                    <asp:ListItem Value="10">CSP</asp:ListItem>

                </asp:DropDownList>            
            </td>
            <td class="ems-width-50">

            </td>
            <td>
                &nbsp;</td>
        </tr>
        <tr>
            <td class="ems-height-35 ems-width-100">
                Location:
            </td>
            <td>

                <asp:DropDownList ID="ddlLocID" runat="server" Visible="True" CssClass="form-control ems-width-100-pct ems-height-32"/>

            </td>
            <td class="ems-width-50">

            </td>
            <td>
                &nbsp;</td>
        </tr>
        <tr>
            <td class="ems-height-35">
                Report Type:
            </td>
            <td>

                <asp:DropDownList runat="server" ID="ddlReportType" CssClass="form-control ems-width-100-pct ems-height-32">
                    <asp:ListItem Value="0">SELECT REPORT TYPE</asp:ListItem>
                    <asp:ListItem Value="MTTR" Enabled="False">MTTR</asp:ListItem>
                    <asp:ListItem Value="BM WAITING TIME" Enabled="False">BM WAITING TIME</asp:ListItem>
                    <asp:ListItem Value="LONG BM" Enabled="False">LONG BM</asp:ListItem>
                    <asp:ListItem Value="RE-OCCURRING BM" Enabled="False">RE-OCCURRING BM</asp:ListItem>
                    <asp:ListItem Value="QUALITY BM" Enabled="False">QUALITY BM</asp:ListItem>
                    <asp:ListItem Value="MTTR PER PERSON" Enabled="False">MTTR PER PERSON</asp:ListItem>
                    <asp:ListItem Value="CHANGE PARTS" Enabled="False">CHANGE PARTS</asp:ListItem>
                    <asp:ListItem Value="QUANTITY BM" Enabled="False">QUANTITY BM</asp:ListItem>
                    <asp:ListItem Value="AKAPEN BM" Enabled="False">AKAPEN BM</asp:ListItem>
                    <asp:ListItem Value="BM PER MACHINE" Enabled="False">BM PER MACHINE</asp:ListItem>
                    <asp:ListItem>BM CONDITION</asp:ListItem>
                    <asp:ListItem Value="STOPTIME CONDITION"></asp:ListItem>
                    <asp:ListItem>OCC/ MACHINE CONDITION</asp:ListItem>
                    <asp:ListItem>LONG BM (10H over) CONDITION</asp:ListItem>
                    <asp:ListItem Value="PER BM POINT">PER BM POINT</asp:ListItem>
                </asp:DropDownList>

            </td>
            <td></td>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td class="ems-height-35">
                Month:
            </td>
            <td>

                <asp:DropDownList runat="server" ID="ddlCMonth" CssClass="form-control ems-width-100-pct ems-height-32">
                        <asp:ListItem Value="0">Select Month</asp:ListItem>
                        <asp:ListItem Value="01">JAN</asp:ListItem>
                        <asp:ListItem Value="02">FEB</asp:ListItem>
                        <asp:ListItem Value="03">MAR</asp:ListItem>
                        <asp:ListItem Value="04">APR</asp:ListItem>
                        <asp:ListItem Value="05">MAY</asp:ListItem>
                        <asp:ListItem Value="06">JUN</asp:ListItem>
                        <asp:ListItem Value="07">JUL</asp:ListItem>
                        <asp:ListItem Value="08">AUG</asp:ListItem>
                        <asp:ListItem Value="09">SEP</asp:ListItem>
                        <asp:ListItem Value="10">OCT</asp:ListItem>
                        <asp:ListItem Value="11">NOV</asp:ListItem>
                        <asp:ListItem Value="12">DEC</asp:ListItem>
                    </asp:DropDownList>

            </td>
            <td></td>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td class="ems-height-35">
                Year:
            </td>
            <td>

                    <asp:DropDownList runat="server" ID="ddlYear" AutoPostBack="true" CssClass="form-control ems-width-100-pct" Enabled="true">
                        <asp:ListItem Value="2019">2019</asp:ListItem>
                        <asp:ListItem Value="2020">2020</asp:ListItem>
                        <asp:ListItem Value="2021">2021</asp:ListItem>
                        <asp:ListItem Value="2022">2022</asp:ListItem>
                    </asp:DropDownList>                    
                
            </td>
            <td></td>
            <td></td>
        </tr>
    </table>
    <div class="btn-group ems-pt-15">
                <asp:Button runat="server" ID="btnUpdate" Text="UPDATE" OnClick="btnUpdate_Click" CssClass="btn btn-primary ems-width-130"/>               
                <asp:Button runat="server" ID="btnDownload" Text="DOWNLOAD" CssClass="btn btn-default ems-width-130"/>
                <asp:Button runat="server" ID="btnExportData" Text="EXPORT DATA" OnClick="btnExportData_Click" CssClass="btn btn-default ems-width-130"/></div>
   <table class="ems-visibility-hidden"><tr><td><strong>GRAPH LEGEND:</strong> &nbsp;</td><td><asp:Image runat="server" ID="imglgegend" ImageUrl="../../Assets/Images/legend.png" /></td></tr></table><br>
    <table>
        <%If ddlReportType.SelectedValue = "BM CONDITION" Then %>
        <tr>    
            <td>
                <asp:Chart ID="chartBMCon" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="BM CONDITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series1" ChartType="Spline" BorderWidth="3" Legend="myLegend" LegendText="IN" ChartArea="ChartArea1" IsValueShownAsLabel="true" Color="#0066cc">
                            <Points></Points>
                        </asp:Series>
                        <asp:Series Name="Series2" ChartType="Spline" BorderWidth="3" Legend="myLegend" LegendText="OUT" ChartArea="ChartArea1" IsValueShownAsLabel="true" Color="#ff6666">
                            <Points></Points>
                        </asp:Series>
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="REM" IsValueShownAsLabel="true" Color="#99ccff">
                            <Points></Points>
                        </asp:Series>
                        <%--<asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>                      
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>--%>

                        <%--<asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>--%>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1" >
                            
                            <AxisX Interval="1" LineDashStyle="Dot">
                                <MajorGrid Enabled="False" />
                            </AxisX>
                            <AxisY Title="OCCURRENCE" LineDashStyle="NotSet"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Alignment="Center" Docking="Bottom" Enabled="true"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Raised" />
                </asp:Chart>
            </td>
        </tr>
        <% End If %>
        <%If ddlReportType.SelectedValue = "STOPTIME CONDITION" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartSTOPTIMECON" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="STOPTIME CONDITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series1" ChartType="StackedColumn" Legend="myLegend" LegendText="MTTR" ChartArea="ChartArea1" IsValueShownAsLabel="true" Color="#0066cc">
                            <Points></Points>
                        </asp:Series>
                        <asp:Series Name="Series2" ChartType="StackedColumn" Legend="myLegend" LegendText="WT" ChartArea="ChartArea1" IsValueShownAsLabel="true" Color="#ff6666">
                            <Points></Points>
                        </asp:Series>
                        <asp:Series Name="Series3" ChartType="Line" Legend="myLegend" ChartArea="ChartArea1" LegendText="BM Loss (%)" IsValueShownAsLabel="true" Color="#009900">
                            <Points></Points>
                        </asp:Series>
                        <%--<asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>                      
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>--%>

                        <%--<asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>--%>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1" >
                            
                            <AxisX Interval="1" LineDashStyle="Dot">
                                <MajorGrid Enabled="False" />
                            </AxisX>
                            <AxisY Title="STOP TIME (min)" LineDashStyle="NotSet"></AxisY>
                            <AxisY2 Title="LOSS (%)" LineDashStyle="NotSet"></AxisY2>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Alignment="Center" Docking="Bottom" Enabled="true"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Raised" />
                </asp:Chart>
            </td>
        </tr>
        <% End If %>
        <%If ddlReportType.SelectedValue = "PER BM POINT" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartPerBMPoint" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="PER BM POINT"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>
                        <%--<asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>                      
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>--%>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1" >
                            
                            <AxisX Title="MONTH" Interval="1" LineDashStyle="Dot">
                                <MajorGrid Enabled="False" />
                            </AxisX>
                            <AxisY Title="TOTAL OCCURRENCE" LineDashStyle="NotSet"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Alignment="Center" Docking="Bottom" Enabled="false"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Raised" />
                </asp:Chart>
            </td>
        </tr>
        <% End If %>
        <%If ddlReportType.SelectedValue = "OCC/ MACHINE CONDITION" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartOCCMC" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="OCC/ MACHINE CONDITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series1" ChartType="Line" LegendText="Occurrence/ Machine" Legend="myLegend" BorderDashStyle="Solid" ChartArea="ChartArea1" IsValueShownAsLabel="true" Color="#3399ff">
                            <Points></Points>
                        </asp:Series>
                        <%--<asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>                      
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>--%>

                        <asp:Series Name="Series5" ChartType="Column" BorderWidth="2" Legend="myLegend" ChartArea="ChartArea1" LegendText="No. of M/C" IsValueShownAsLabel="false" Color="#99ff66">
                            <Points></Points>
                        </asp:Series>

                        <%--<asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>--%>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1" >
                            
                            <AxisX Interval="1" LineDashStyle="Dot">
                                <MajorGrid Enabled="False" />
                            </AxisX>
                            <AxisY2 Title="OCCURRENCE" LineDashStyle="NotSet"></AxisY2>
                            <AxisY Title="QUANTITY" LineDashStyle="NotSet"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Alignment="Center" Docking="Bottom" Enabled="true"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Raised" />
                </asp:Chart>
            </td>
        </tr>
        <% End If %>
        <%If ddlReportType.SelectedValue = "LONG BM (10H over) CONDITION" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartLongBM" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="LONG BM (10H over) CONDITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series1" LegendText="Long BM (10H over)" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" IsValueShownAsLabel="true" Color="#ff9966">
                            <Points></Points>
                        </asp:Series>
                        <%--<asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>                      
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>--%>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1" >
                            
                            <AxisX Title="MONTH" Interval="1" LineDashStyle="Dot">
                                <MajorGrid Enabled="False" />
                            </AxisX>
                            <AxisY Title="Long BM (10H over)" LineDashStyle="NotSet"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATIONS" Enabled="false"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Raised" />
                </asp:Chart>
            </td>
        </tr>
        <% End If %>
        <%If ddlReportType.SelectedValue = "MTTR" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartMTTR" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY MTTR TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>                        
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>                        
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1" >
                            
                            <AxisX Title="MONTH" Interval="1" LineDashStyle="Dot">
                                <MajorGrid Enabled="False" />
                            </AxisX>
                            <AxisY Title="TOTAL TIME OF REPAIR (MIN)" LineDashStyle="NotSet"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATIONS" Enabled="false"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Raised" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End If  %>
        <%If ddlProcID.SelectedValue <> "0" And ddlReportType.SelectedValue = "BM WAITING TIME" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartWT" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY WAITING TIME TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" >
                            <Points></Points>
                        </asp:Series>
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Title="MONTH" Interval="1">
                                <MajorGrid Interval="Auto" />
                            </AxisX>
                            <AxisY Title="TOTAL WAITING TIME (MIN)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATIONS" Enabled="false"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End If %>
        <%If ddlProcID.SelectedValue <> "0" And ddlReportType.SelectedValue = "LONG BM" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartLBM" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY LONG BM TIME TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Title="MONTH" Interval="1"></AxisX>
                            <AxisY Title="TOTAL COUNT OF LONG TIME BM REPAIR (QTY)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATIONS" Enabled="false"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End if %>
        <%If (ddlProcID.SelectedValue <> "0" And (ddlReportType.SelectedValue = "RE-OCCURRING BM" ) And ddlDuration.SelectedValue = "MONTHLY") Then %>
        <tr>
            <td>
                <asp:Chart ID="chartRBM" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY RE-OCCURING TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>

                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Interval="1"></AxisX>
                            <AxisY Title="TOTAL COUNT OF RE-OCCURING BM (QTY)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATIONS" Enabled="false"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End If %>
        <%If ddlProcID.SelectedValue <> "0" And (ddlReportType.SelectedValue = "RE-OCCURRING BM") And ddlDuration.SelectedValue = "MONTHLY" Then

#End ExternalSource

#ExternalSource ("C:\Work\Clients\Rohm\Dev\Repos\eMaintenanceSystem\eMaintenanceSystem\eMaintenanceSystem\Process\TE_Report\rptGenReports_TE.aspx", 12)
            End If

#End ExternalSource

#ExternalSource ("C:\Work\Clients\Rohm\Dev\Repos\eMaintenanceSystem\eMaintenanceSystem\eMaintenanceSystem\Process\TE_Report\rptGenReports_TE.aspx", 13)
            If ddlProcID.SelectedValue <> "0" And ddlReportType.SelectedValue = "QUALITY BM" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartQBM" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY QUALITY ISSUE TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>

                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Title="MONTH" Interval="1"></AxisX>
                            <AxisY Title="TOTAL COUNT OF QUALITY ISSUE (QTY)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATIONS" Enabled="false"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End if %>
        <%If ddlProcID.SelectedValue <> "0" And ddlReportType.SelectedValue = "MTTR PER PERSON" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartMTTRPP" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY MTTR PER PERSON TRANSITION"></asp:Title>
                    </Titles>
                    
                    <Series>
                       <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Title="Days">
                                
                            </AxisX>
                            <AxisY Title="TOTAL TIME OF REPAIR (MIN)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATION" LegendStyle="Column" TableStyle="Wide" Enabled="false"></asp:Legend>
                        
                    </Legends>
                    
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End if %>
        <%If ddlProcID.SelectedValue <> "0" And ddlReportType.SelectedValue = "CHANGE PARTS"  Then %>
        <tr>
            <td>
                <asp:Chart ID="chartCP" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY BM CHANGE PARTS TRANSITION"></asp:Title>
                    </Titles>
                    
                    <Series>
                       <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>

                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Title="Days">
                                
                            </AxisX>
                            <AxisY Title="TOTAL BM WITH CHANGE PARTS (QTY)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATION" LegendStyle="Column" TableStyle="Wide" Enabled="false"></asp:Legend>
                        
                    </Legends>
                    
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End if %>
        <%If ddlProcID.SelectedValue <> "0" And ddlReportType.SelectedValue = "QUANTITY BM"  Then %>
        <tr>
            <td>
                <asp:Chart ID="chartQTYBM" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY QUANTITY BM TRANSITION"></asp:Title>
                    </Titles>
                    
                    <Series>
                       <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Title="Months">
                                
                            </AxisX>
                            <AxisY Title="TOTAL QUANTITY BM (QTY)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATION" LegendStyle="Column" TableStyle="Wide" Enabled="false"></asp:Legend>
                        
                    </Legends>
                    
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End if %>
        <%If ddlProcID.SelectedValue <> "0" And ddlReportType.SelectedValue = "AKAPEN BM"  Then %>
        <tr>
            <td>
                <asp:Chart ID="chartAKAPENBM" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleALL" Text="MONTHLY AKAPEN BM TRANSITION"></asp:Title>
                    </Titles>
                    
                    <Series>
                       <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                            <Points></Points>
                        </asp:Series>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1">

                            <AxisX Title="Months">
                                
                            </AxisX>
                            <AxisY Title="TOTAL AKAPEN BM (QTY)"></AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATION" LegendStyle="Column" TableStyle="Wide" Enabled="false"></asp:Legend>
                        
                    </Legends>
                    
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr><td>&nbsp;</td></tr>
        <% End if %>
        <%If ddlReportType.SelectedValue = "BM PER MACHINE"  Then %>
        <tr>
            <td>
                <asp:Chart ID="chartBMRate" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray">
                    <Titles>
                        <asp:Title Name="titleBMRate" Text="DAILY BM PER MACHINE TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        
                        <asp:Series ChartArea="ChartArea2" IsValueShownAsLabel="True" Legend="myLegend" Name="LSI2-3F" BorderWidth="3" MarkerSize="3" MarkerStyle="Circle" Font="Microsoft Sans Serif, 5pt">
                            <SmartLabelStyle CalloutStyle="None" />
                        </asp:Series>
                        <asp:Series ChartArea="ChartArea2" IsValueShownAsLabel="True" Legend="myLegend" Name="LSI2-2F" BorderWidth="3" MarkerSize="3" MarkerStyle="Circle" Font="Microsoft Sans Serif, 5pt">
                        </asp:Series>
                        <asp:Series ChartArea="ChartArea2" IsValueShownAsLabel="True" Legend="myLegend" Name="LSI2-1F" BorderWidth="3" MarkerSize="3" MarkerStyle="Circle" Font="Microsoft Sans Serif, 5pt">
                        </asp:Series>
                        <asp:Series ChartArea="ChartArea2" IsValueShownAsLabel="True" Legend="myLegend" Name="LSI1-2F" BorderWidth="3" MarkerSize="3" MarkerStyle="Circle" Font="Microsoft Sans Serif, 5pt">
                        </asp:Series>
                        <asp:Series ChartArea="ChartArea2" IsValueShownAsLabel="True" Legend="myLegend" Name="LSI1-1F" BorderWidth="3" MarkerSize="3" MarkerStyle="Circle" Font="Microsoft Sans Serif, 5pt">
                        </asp:Series>
                        <asp:Series ChartArea="ChartArea2" IsValueShownAsLabel="True" Legend="myLegend" Name="LSI3-2F" BorderWidth="3" MarkerSize="5" MarkerStyle="Circle" Font="Microsoft Sans Serif, 5pt">
                        </asp:Series>
                        
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea2">

                            <AxisX Title="Date" IntervalAutoMode="VariableCount" Interval="1">
                                
                                <MajorGrid Enabled="False" />
                                
                                <LabelStyle Angle="-70" IsEndLabelVisible="False" Interval="1" />
                                
                            </AxisX>
                            <AxisY Title="BM PER MACHINE">
                                <MajorGrid LineDashStyle="Dot" />
                            </AxisY>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATION" LegendStyle="Row" TableStyle="Wide" Alignment="Center" Docking="Bottom"></asp:Legend>
                        
                    </Legends>
                    
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <tr>
            <td>
                <asp:Chart ID="chart1" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray" Visible="False">
                    <Titles>
                        <asp:Title Name="titleBMRate" Text="DAILY BM PER MACHINE TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        
                        <asp:Series ChartArea="ChartArea2" IsValueShownAsLabel="True" Legend="myLegend" Name="LSI2-3F" BorderWidth="3" MarkerSize="3" MarkerStyle="Circle" Font="Microsoft Sans Serif, 5pt">
                            <SmartLabelStyle CalloutStyle="None" />
                        </asp:Series>
                        <asp:Series BorderWidth="3" ChartArea="ChartArea2" ChartType="Spline" Color="192, 0, 0" Font="Microsoft Sans Serif, 6pt" IsValueShownAsLabel="True" Legend="myLegend" Name="BM Qty" YAxisType="Secondary">
                        </asp:Series>
                        <asp:Series BorderDashStyle="Dash" BorderWidth="2" ChartArea="ChartArea2" ChartType="Spline" Color="SeaGreen" Font="Microsoft Sans Serif, 6pt" IsValueShownAsLabel="True" Legend="myLegend" Name="Running MC" YAxisType="Secondary">
                        </asp:Series>
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea2">

                            <AxisX Title="Date" IntervalAutoMode="VariableCount" Interval="1">
                                
                                <MajorGrid Enabled="False" />
                                
                                <LabelStyle Angle="-70" IsEndLabelVisible="False" Interval="1" />
                                
                            </AxisX>
                            <AxisY Title="BM PER MACHINE">
                                <MajorGrid LineDashStyle="Dot" />
                            </AxisY>
                            <AxisX2>
                                <MajorGrid Enabled="False" />
                            </AxisX2>
                            <AxisY2 Title="BM/Running MC">
                                <MajorGrid Enabled="False" />
                            </AxisY2>
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATION" LegendStyle="Row" TableStyle="Wide" Alignment="Center" Docking="Bottom"></asp:Legend>
                        
                    </Legends>
                    
                    <BorderSkin SkinStyle="Emboss" />
                </asp:Chart>
            </td>
        </tr>
        <% End If %>
        <%If ddlProcID.SelectedValue = "0123" And ddlReportType.SelectedValue <> "0123" And ddlLocID.SelectedValue <> "0123" Then %>
        <tr>
            <td>
                <asp:Chart ID="chartAllProc" runat="server" Width="1200px" Height="400" BorderWidth="1PX" BorderColor="DimGray" Visible="true">
                    <Titles>
                        <asp:Title Name="titleALL" Text="[EG::LOCATION] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                    </Titles>
                    <Series>
                        <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="DC" IsValueShownAsLabel="true" Color="Blue">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="DB" IsValueShownAsLabel="true" Color="Orange">
                            <Points></Points>
                        </asp:Series>

                        
                        <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="WB" IsValueShownAsLabel="true" Color="Green">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="MP" IsValueShownAsLabel="true" Color="darkviolet">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series5" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="PL" IsValueShownAsLabel="true" Color="Pink">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series6" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="FL" IsValueShownAsLabel="true" Color="Brown">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="SINGULATION" IsValueShownAsLabel="true" Color="darkviolet" Enabled="False">
                            <Points></Points>
                        </asp:Series>
                        
                        <asp:Series Name="Series8" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="FT" IsValueShownAsLabel="true" Color="Gray">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series9" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="TP" IsValueShownAsLabel="true" Color="SkyBlue">
                            <Points></Points>
                        </asp:Series>

                        <asp:Series Name="Series10" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="EDS" IsValueShownAsLabel="true" Color="DarkBlue">
                            <Points></Points>
                        </asp:Series>
                    </Series>
                    <ChartAreas>
                        <asp:ChartArea Name="ChartArea1" >
                            
                            
                        </asp:ChartArea>
                        
                    </ChartAreas>
                    <Legends>
                        <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center"></asp:Legend>
                    </Legends>
                    <BorderSkin SkinStyle="Raised" />
                </asp:Chart>
            </td>
        </tr>    
        <%End If %>
        <%If ddlProcID.SelectedValue = "0" And ddlReportType.SelectedValue <> "0" And ddlLocID.SelectedValue = "0" Then %>
        <tr>
            <td>
                <table>
                    <tr>
                        <td>
                            <asp:Chart ID="chartALL1" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray" Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1">
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet" LabelAutoFitStyle="DecreaseFont" IsLabelAutoFit="true"></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center"  Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>            
                        </td>
                        <td>&nbsp;</td>
                        <td>
                            <asp:Chart ID="chartALL2" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>

                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet"></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                        <td>&nbsp;</td>
                        <td>
                            <asp:Chart ID="chartALL3" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet" ></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                    </tr>
                    <tr><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                    <tr>                        
                        <td>
                            <asp:Chart ID="chartALL4" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet"></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                        <td>&nbsp;</td>
                        <td>
                            <asp:Chart ID="chartALL5" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet" ></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                        <td>&nbsp;</td>
                        <td>
                            <asp:Chart ID="chartALL6" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet"></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                    </tr>
                    <tr><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                    <tr>
                        <td>
                            <asp:Chart ID="chartALL7" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet" ></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                        <td>&nbsp;</td>
                        <td>
                            <asp:Chart ID="chartALL8" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet" ></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                        <td>&nbsp;</td>
                        <td>
                            <asp:Chart ID="chartALL9" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />                                            
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet" ></AxisY>
                                        <Position Height="74.6356049" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                    </tr>
                    <tr><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                    <tr>
                        <td>
                            <asp:Chart ID="chartALL10" runat="server" Width="425px" Height="225" BorderWidth="1PX" BorderColor="DimGray"  Visible="false">
                                <Titles>
                                    <asp:Title Name="titleALL" Text="[EG::FL] - MONTHLY [EG::MTTR] TRANSITION"></asp:Title>
                                </Titles>
                                <Series>
                                    <asp:Series Name="Series4" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI3" IsValueShownAsLabel="true" Color="Blue" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series3" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-3F" IsValueShownAsLabel="true" Color="Orange" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                        
                                    <asp:Series Name="Series2" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-2F" IsValueShownAsLabel="true" Color="Green" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series7" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI2-1F" IsValueShownAsLabel="true" Color="Brown" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>
                        
                                    <asp:Series Name="Series1" ChartType="Column" Legend="myLegend" ChartArea="ChartArea1" LegendText="LSI1" IsValueShownAsLabel="true" Color="darkviolet" Font="Microsoft Sans Serif, 5pt">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series5" ChartType="Spline" BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="TARGET" IsValueShownAsLabel="false" Color="Red">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series6" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Solid" Legend="myLegend" ChartArea="ChartArea1" LegendText="AVERAGE" IsValueShownAsLabel="false" Color="BLACK">
                                        <Points></Points>
                                    </asp:Series>

                                    <asp:Series Name="Series8" ChartType="Spline" MarkerStyle="Circle"  BorderDashStyle="Dash" Legend="myLegend" ChartArea="ChartArea1" LegendText="ACTION LINE" IsValueShownAsLabel="false" Color="Lime">
                                        <Points></Points>
                                    </asp:Series>
                        
                                </Series>
                                <ChartAreas>
                                    <asp:ChartArea Name="ChartArea1" >
                            
                                        <AxisX Interval="1" LineDashStyle="Dot">
                                            <MajorGrid Enabled="False" />
                                        </AxisX>
                                        <AxisY LineDashStyle="NotSet" Enabled="False"></AxisY>
                                        <Position Height="47.08203" Width="95.04717" X="1" Y="17.676897" />
                                    </asp:ChartArea>
                        
                                </ChartAreas>
                                <Legends>
                                    <asp:Legend Name="myLegend" Title="LOCATIONS" Docking="Bottom" Alignment="Center" Enabled="false"></asp:Legend>
                                </Legends>
                                <BorderSkin SkinStyle="Raised" />
                            </asp:Chart>
                        </td>
                        <td>&nbsp;</td>
                        <td>&nbsp;</td>
                        <td>&nbsp;</td>
                        <td>&nbsp;</td>
                    </tr>
                    <tr><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td><td>&nbsp;</td></tr>
                </table>
            </td>            
        </tr>
        <%End if %>
    </table>
        <table class="ems-visibility-visible">
        <tr>
            <td class="ems-height-30">&nbsp;</td>
            <td> <asp:DropDownList ID="ddlProcID" runat="server" Visible="false" AutoPostBack="true" OnSelectedIndexChanged="ddlProcID_SelectedIndexChanged" CssClass="ems-width-110"/></td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td> 
                &nbsp;</td>
            <td>&nbsp;</td>
            <td><%--Duration:--%></td>
            <td>
                <asp:DropDownList runat="server" ID="ddlDuration" AutoPostBack="true" OnSelectedIndexChanged="ddlDuration_SelectedIndexChanged" Enabled="false" Visible="False" CssClass="ems-width-128">
                    <asp:ListItem Value="MONTHLY" Selected="True">MONTHLY</asp:ListItem>
                    <asp:ListItem Value="WEEKLY">WEEKLY</asp:ListItem>
                    <asp:ListItem Value="DAILY">DAILY</asp:ListItem>
                </asp:DropDownList>
            </td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;<td>
                &nbsp;
            </td>
            
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td><% If ddlDuration.SelectedValue = "DAILY" Then %> From: <% End if %></td>
            <td>
                <% If ddlDuration.SelectedValue = "MONTHLYX" And ddlReportType.SelectedValue = "MTTR PER PERSON" Then %>
                Month: <asp:DropDownList runat="server" ID="ddlMonth" AutoPostBack="true">
                            <asp:ListItem Value="0">Select</asp:ListItem>
                            <asp:ListItem Value="1">JAN</asp:ListItem>
                    <asp:ListItem Value="2">FEB</asp:ListItem>
                    <asp:ListItem Value="3">MAR</asp:ListItem>
                    <asp:ListItem Value="4">APR</asp:ListItem>
                    <asp:ListItem Value="5">MAY</asp:ListItem>
                    <asp:ListItem Value="6">JUN</asp:ListItem>
                    <asp:ListItem Value="7">JUL</asp:ListItem>
                    <asp:ListItem Value="8">AUG</asp:ListItem>
                    <asp:ListItem Value="9">SEP</asp:ListItem>
                    <asp:ListItem Value="10">OCT</asp:ListItem>
                    <asp:ListItem Value="11">NOV</asp:ListItem>
                    <asp:ListItem Value="12">DEC</asp:ListItem>
                       </asp:DropDownList>
                
                <% end If %>
                <% If ddlDuration.SelectedValue = "WEEKLY" Then %>
                From: <asp:DropDownList runat="server" ID="ddlWWFrom" AutoPostBack="true"></asp:DropDownList> 
                To: <asp:DropDownList runat="server" ID="ddlWWTo" AutoPostBack="true"></asp:DropDownList> 
                <% end if %>
                <% If ddlDuration.SelectedValue = "DAILY" Then %>
                <asp:TextBox runat="server" ID="tbxDateFrom" onkeydown="return false" onpaste="return false" AutoPostBack="True" AutoCompleteType="Disabled"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender2" runat="server" TargetControlID="tbxDateFrom" />
    &nbsp;<% End If %></td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td class="ems-height-30">&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td><%--Mc Type:--%></td>
            <td><asp:CheckBox runat="server" ID="cbMcType" Enabled="false" AutoPostBack="true" OnCheckedChanged="cbMcType_CheckedChanged" Visible="False"/>&nbsp;<asp:DropDownList ID="ddlMCTypeID" runat="server" Visible="False" AutoPostBack="true" OnSelectedIndexChanged="ddlMCTypeID_SelectedIndexChanged" Enabled="false" CssClass="ems-width-110"/></td>
            <td>&nbsp;</td>
            <td><%--BM Case:--%></td>
            <td><asp:CheckBox runat="server" ID="cbBMCase" Enabled="false" AutoPostBack="true" OnCheckedChanged="cbBMCase_CheckedChanged" Visible="False"/>&nbsp;<asp:DropDownList ID="ddlBMCase" runat="server" Visible="False" AutoPostBack="true" OnSelectedIndexChanged="ddlBMCase_SelectedIndexChanged" Enabled="false" CssClass="ems-width-110"/></td>
            <td>&nbsp;</td>
            <td><%--Mc Unit:--%></td>
            <td><asp:CheckBox runat="server" ID="cbMcUnit" Enabled="false" AutoPostBack="true" OnCheckedChanged="cbMcUnit_CheckedChanged" Visible="False"/>&nbsp;<asp:DropDownList ID="ddlMcUnit" runat="server" Visible="False" AutoPostBack="true" OnSelectedIndexChanged="ddlMcUnit_SelectedIndexChanged" Enabled="false" CssClass="ems-width-110"/></td>
            
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td><% If ddlDuration.SelectedValue = "DAILY" Then %> To:<% End if %></td>
            <td><% If ddlDuration.SelectedValue = "DAILY" Then %>

                <asp:TextBox ID="tbxDateTo" runat="server" onkeydown="return false" onpaste="return false" AutoPostBack="True" AutoCompleteType="Disabled"></asp:TextBox>
            <ajaxToolkit:CalendarExtender ID="CalendarExtender1" runat="server" TargetControlID="tbxDateTo"/> 
                <% end if %>
            </td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td class="ems-height-30"><%--Category:--%></td>
            <td><asp:DropDownList ID = "ddlPMCategory" runat="server" Visible="False" CssClass="ems-width-110"/></td>
            <td>&nbsp;</td>
            <td><%--Machine No:--%></td>
            <td><asp:CheckBox runat="server" ID="cbMcNo" Enabled="false" AutoPostBack="true" OnCheckedChanged="cbMcNo_CheckedChanged" Visible="False"/>&nbsp;<asp:DropDownList ID="ddlMCNo" runat="server" Visible="False" AutoPostBack="true" OnSelectedIndexChanged="ddlMCNo_SelectedIndexChanged" Enabled="false" CssClass="ems-width-110"/></td>
            <td>&nbsp;</td>
            <td><%--Package:--%></td>
            <td><asp:CheckBox runat="server" ID="cbPackage" Enabled="false" AutoPostBack="true" OnCheckedChanged="cbPackage_CheckedChanged" Visible="False"/>&nbsp;<asp:DropDownList ID="ddlPackage" runat="server" Visible="False" AutoPostBack="true" Enabled="false" CssClass="ems-width-110"/></td>
            <td>&nbsp;</td>
            <td><%-- Year: --%></td>
            <td>
                
            &nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            <td>&nbsp;</td>
            
            <td>&nbsp;</td>
        </tr>
    </table><br/>
</div>    
<br/><br/>
</asp:Content>