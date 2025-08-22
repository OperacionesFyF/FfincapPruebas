<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ReporteIncapacidadesEstados.aspx.vb" Inherits="Ffincap.ReporteIncapacidadesEstados" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
    
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">REPORTE ESTADOS</h2>
        </div>
    
      <table id="tblExcepcion" runat="server" style="width: 100%; max-width: 700px;">
    <tr>
        <td colspan="2">
            <asp:ScriptManager ID="ScriptManager1" runat="server" EnableScriptGlobalization="True" />
        </td>
    </tr>

    <!-- Rango de fechas -->
    <tr>
        <td class="primeraColumna" style="width: 150px;">
            <asp:Label ID="lblFecha" runat="server" Text="Fechas: *" CssClass="fijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtFechaInicial" runat="server" CssClass="textBoxDatosIngreso" />
            <asp:CalendarExtender ID="calFechaInicial" TargetControlID="txtFechaInicial" Format="yyyy-MM-dd" runat="server" />

            <asp:Label ID="lblTAFechas" runat="server" Text=" a " CssClass="labelFijo" />

            <asp:TextBox ID="txtFechaFinal" runat="server" CssClass="textBoxDatosIngreso" />
            <asp:CalendarExtender ID="calFechaFinal" TargetControlID="txtFechaFinal" Format="yyyy-MM-dd" runat="server" />
        </td>
    </tr>

    <!-- Número identificación -->
    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblNumeroIdentificacion" runat="server" Text="Número identificación:" CssClass="labelFijo" />
        </td>
        <td>
            <asp:TextBox ID="txtNumeroIdentificacion" runat="server" CssClass="textBoxDatosIngreso" />
        </td>
    </tr>

    <!-- Estado -->
    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblEstado" runat="server" Text="Estado:" CssClass="labelFijo" />
        </td>
        <td>
            <asp:DropDownList ID="ddlEstado" runat="server" CssClass="textBoxDatosIngreso">
                <asp:ListItem Text="-- Seleccione --" Value="" />
                <asp:ListItem Text="Autorizado pago parcial" Value="10" />
                <asp:ListItem Text="Autorizado para pago" Value="5" />
                <asp:ListItem Text="Autorizado sin pago" Value="9" />
                <asp:ListItem Text="Devuelta" Value="3" />
                <asp:ListItem Text="Eliminada" Value="6" />
                <asp:ListItem Text="Pagado" Value="7" />
                <asp:ListItem Text="Pago parcial" Value="11" />
                <asp:ListItem Text="Radicada" Value="1" />
                <asp:ListItem Text="Rechazada" Value="4" />
                <asp:ListItem Text="Reenviado" Value="8" />
                <asp:ListItem Text="Tramitada" Value="2" />
            </asp:DropDownList>
        </td>
    </tr>

    <!-- Botón Buscar -->
    <tr>
        <td colspan="2" style="padding-top: 15px;">
            <asp:Button ID="btnBuscar" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" />
        </td>
    </tr>

    <!-- Espacio -->
    <tr><td colspan="2">&nbsp;</td></tr>

    <!-- Mensajes de error -->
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
