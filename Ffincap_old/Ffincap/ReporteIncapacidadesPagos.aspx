<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ReporteIncapacidadesPagos.aspx.vb" Inherits="Ffincap.ReporteIncapacidadesPagos" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css" />
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css" />
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">REPORTE PAGOS</h2>
        </div>
        <table id="tblExcepcion" runat="server" style="width: 100%; max-width: 700px;">
            <tr>
                <td colspan="2">
                    <asp:ScriptManager ID="ScriptManager1" runat="server" EnableScriptGlobalization="True" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" style="width: 160px;">
                    <asp:Label ID="lblFecha" runat="server" Text="Rango desde : *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtFechaInicial" runat="server" CssClass="textBoxDatosIngreso" />
                    <asp:CalendarExtender ID="calFechaInicial" TargetControlID="txtFechaInicial" Format="yyyy-MM-dd" runat="server" />
                    <asp:Label ID="lblTAFechas" runat="server" Text=" Hasta " CssClass="labelFijo" />
                    <asp:TextBox ID="txtFechaFinal" runat="server" CssClass="textBoxDatosIngreso" />
                    <asp:CalendarExtender ID="calFechaFinal" TargetControlID="txtFechaFinal" Format="yyyy-MM-dd" runat="server" />
                </td>
            </tr>
            <tr>
                <td colspan="2" style="padding-top: 15px;">
                    <asp:Button ID="btnBuscar" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" />
                    <asp:Button ID="btnHistorico" runat="server" Text="Histórico (Todos)" CssClass="miBoton btnRegistrar" style="margin-left: 10px;" />
                </td>
            </tr>
            <tr><td colspan="2">&nbsp;</td></tr>
            <tr>
                <td>
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false" />
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
                </td>
            </tr>
        </table>
    </div>
</asp:Content>