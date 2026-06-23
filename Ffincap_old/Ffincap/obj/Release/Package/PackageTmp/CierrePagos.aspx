<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CierrePagos.aspx.vb" Inherits="Ffincap.CierrePgos" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
<style type="text/css">
.ajax__calendar_container {
    position: absolute !important;
    z-index: 200000 !important;
}
.ajax__calendar {
    z-index: 200001 !important;
}
.ajax__calendar_container table {
    background-color: white !important;
    border: 1px solid #ccc !important;
    box-shadow: 0 4px 12px rgba(0,0,0,0.35) !important;
}
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div style="display: flex; justify-content: center; align-items: center; padding-top: 40px;">
        <div class="cajaOpaca" style="max-width: 700px; width: 100%;">
            <div style="text-align: center; margin-bottom: 20px;">
                <h2 class="titulo-form">CIERRE CONTABLE</h2>
            </div>
            <asp:ScriptManager ID="ScriptManager1" runat="server" EnableScriptGlobalization="True" />
            <table id="tblExcepcion" runat="server" style="margin: 0 auto; width: 100%;">
                <tr>
                    <td style="width: 50%; padding-right: 10px;">
                        <asp:Label ID="lblFecha" runat="server" Text="FECHA INICIO:" CssClass="fijoLabel" />
                        <asp:TextBox ID="txtFechaInicial" runat="server" CssClass="textBoxDatosIngreso" />
                        <asp:CalendarExtender ID="calFechaInicial" TargetControlID="txtFechaInicial" Format="yyyy-MM-dd" runat="server" />
                    </td>
                    <td style="width: 50%; padding-left: 10px;">
                        <asp:Label ID="lblFechaFin" runat="server" Text="FECHA FIN:" CssClass="fijoLabel" />
                        <asp:TextBox ID="txtFechaFinal" runat="server" CssClass="textBoxDatosIngreso" />
                        <asp:CalendarExtender ID="calFechaFinal" TargetControlID="txtFechaFinal" Format="yyyy-MM-dd" runat="server" />
                    </td>
                </tr>
                <tr>
                    <td colspan="2" style="text-align: center; padding-top: 15px;">
                        <asp:Button ID="btnBuscar" runat="server" Text="consultar" CssClass="miBoton btnRegistrar" />
                    </td>
                </tr>
                <tr><td colspan="2">&nbsp;</td></tr>
                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
                    </td>
                </tr>
            </table>
        </div>
    </div>
</asp:Content>