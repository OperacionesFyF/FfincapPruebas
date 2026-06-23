<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarCorrecFechas.aspx.vb" Inherits="Ffincap.RegistrarCorrecFechas" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca" style="width:460px">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">CORREGIR FECHAS Y DÍAS</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblNit" runat="server" Text="Nit:" CssClass="fijoLabel"/>
                </td>
                <td width="72%"><a href="RegistrarEps.aspx">RegistrarEps.aspx</a>
                    <asp:TextBox ID="txtNit" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNit" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblNumRadicado" runat="server" Text="Número radicado:" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:TextBox ID="txtNumRadicado" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNumRadicado" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblNumIdentidad" runat="server" Text="Número identidad:" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:TextBox ID="txtNumIdentidad" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNumIdentidad" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblFechaInicio" runat="server" Text="Fecha inicio: *" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:TextBox ID="txtFechaInicio" runat="server" CssClass="textBoxIngresoDatos" type="date" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorFechaInicio" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblFechaFin" runat="server" Text="Fecha fin: *" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:TextBox ID="txtFechaFin" runat="server" CssClass="textBoxIngresoDatos" type="date" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorFechaFin" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblDias" runat="server" Text="Días: *" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:TextBox ID="txtDias" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorDias" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>


            
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnRegistrar" runat="server" Text="Actualizar" CssClass="miBoton btnRegistrar" />
                    <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar" Visible="false" />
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
