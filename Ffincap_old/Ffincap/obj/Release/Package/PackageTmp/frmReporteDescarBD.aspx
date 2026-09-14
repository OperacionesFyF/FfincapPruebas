<%@ Page Language="vb" MasterPageFile="~/Maestra.master" AutoEventWireup="false" CodeBehind="frmReporteDescarBD.aspx.vb" Inherits="Ffincap.frmReporteDescarBD" %>

<%@ Register assembly="Microsoft.ReportViewer.WebForms, Version=15.0.0.0, Culture=neutral, PublicKeyToken=89845dcd8080cc91" namespace="Microsoft.Reporting.WebForms" tagprefix="rsweb" %>

<%@ Register assembly="Microsoft.ReportViewer.WebForms" namespace="Microsoft.Reporting.WebForms" tagprefix="rsweb" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" Runat="Server">
    <style type="text/css">
        .style31
        {
            width: 135px;
        }
        .style36
        {
            width: 200px;
        }
        .TextRight
        {
            TEXT-ALIGN: right;
        }
        .style31
        {
            width: 135px;
        }
        .style36
        {
            width: 172px;
        }
        .TextRight
        {
            TEXT-ALIGN: right;
        }
        .style38
        {
            width: 126px;
        }
        .style40
        {
            width: 135px;
            height: 30px;
        }
        .style41
        {
            width: 172px;
            height: 30px;
        }
        .style42
        {
            width: 101px;
            height: 30px;
        }
        .style44
        {
            width: 6px;
            height: 30px;
        }
        .style45
        {
            width: 126px;
            height: 30px;
        }
        .style46
        {
            width: 83px;
        }
        .style47
        {
            width: 83px;
            height: 30px;
        }
        .style48
        {
            width: 91px;
        }
        .style49
        {
            width: 144px;
        }
        </style>
</asp:Content>
<asp:Content ID="Content2" ContentPlaceHolderID="ContentPlaceHolder2" Runat="Server">
    <table>
        <tr>
            <td>&nbsp;</td>
        </tr>
    </table>
    <asp:ScriptManager id='scriptManager' runat='server' AsyncPostBackTimeout="600" />
    <rsweb:ReportViewer ID="ReportViewer1" runat="server" Font-Names="Verdana" 
        Font-Size="8pt" InteractiveDeviceInfos="(Colección)" 
        WaitMessageFont-Names="Verdana" WaitMessageFont-Size="14pt" 
        ProcessingMode="Remote" Width="100%" Height="394px" 
        InteractivityPostBackMode="AlwaysSynchronous">
        <ServerReport ReportPath="QUERIES/Finales" ReportServerUrl="http://10.10.8.221/reportserver" />
        <LocalReport>
            <DataSources>
                <rsweb:ReportDataSource DataSourceId="SqlDataSource1" Name="DataSet1" />
            </DataSources>
        </LocalReport>
    </rsweb:ReportViewer>
        
    <asp:SqlDataSource ID="SqlDataSource1" runat="server" ConnectionString="<%$ ConnectionStrings:sqlstr %>" 
        SelectCommand="SELECT * FROM [TAplica]"></asp:SqlDataSource>
        
</asp:Content>
