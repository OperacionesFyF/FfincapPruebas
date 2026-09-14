<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarTipoAusencia.aspx.vb" Inherits="Ffincap.RegistrarTipoAusencia" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca" style="width:460px">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">AJUSTAR TIPO AUSENCIA</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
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
                    <asp:Label ID="lblOriEnfermedad" runat="server" Text="Origen enfermedad: *" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:DropDownList class="seleccion" ID="ddlOriEnfermedad" runat="server" CssClass="textBoxIngresoDatos" AutoPostBack="true" OnSelectedIndexChanged="ddlOriEnfermedad_IndexChanged" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorOriEnfermedad" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblTipoContin" runat="server" Text="Tipo contingencia: *" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:DropDownList class="seleccion" ID="ddlTipoContin" runat="server" CssClass="textBoxIngresoDatos" AutoPostBack="true" OnSelectedIndexChanged="ddlOriConting_IndexChanged" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTipoContin" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblTipoAte" runat="server" Text="Tipo atención: *" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:DropDownList class="seleccion" ID="ddlTipoAte" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTipoAte" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="28%">
                    <asp:Label ID="lblTramite" runat="server" Text="Trámite: *" CssClass="fijoLabel"/>
                </td>
                <td width="72%">
                    <asp:DropDownList class="seleccion" ID="ddlTramite" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTramite" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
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




