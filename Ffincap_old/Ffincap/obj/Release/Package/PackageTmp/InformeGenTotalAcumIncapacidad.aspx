<%@ Page Title="Reporte General Incapacidad" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="InformeGenTotalAcumIncapacidad.aspx.vb" Inherits="Ffincap.InformeGenTotalAcumIncapacidad" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
    
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">REPORTE TOTAL ACUMULADO INCAPACIDADES GENERAL</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td colspan="3">
                    <asp:ScriptManager ID="ScriptManager1" runat="server" EnableScriptGlobalization="True" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblFecha" runat="server" Text="Fechas: *" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtFechaInicial" runat="server" CssClass="textBoxDatosIngreso" />
                    <asp:CalendarExtender id="calFechaInicial" TargetControlID="txtFechaInicial" Format="yyyy-MM-dd" runat="server" />
                    <asp:Label ID="lblTAFechas" runat="server" Text=" a " CssClass="labelFijo"/>
                    <asp:TextBox ID="txtFechaFinal" runat="server" CssClass="textBoxDatosIngreso" />
                    <asp:CalendarExtender id="calFechaFinal" TargetControlID="txtFechaFinal" Format="yyyy-MM-dd" runat="server" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblDias" runat="server" Text="Dias Acumul: *" CssClass="fijoLabel" />
                </td>
                <td class="fila-completa">
                    <asp:TextBox ID="txtDias" runat="server" CssClass="textBoxDatosIngreso" />
                    <asp:Label ID="Label1" runat="server" Text=" a " CssClass="labelFijo"/>
                    <asp:TextBox ID="txtDiasF" runat="server" CssClass="textBoxDatosIngreso" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnBuscar" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" />
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false"/>
                </td>
                <td>
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false"/>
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
