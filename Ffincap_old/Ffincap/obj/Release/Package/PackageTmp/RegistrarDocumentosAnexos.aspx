<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarDocumentosAnexos.aspx.vb" Inherits="Ffincap.RegistrarDocumentosAnexos" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <script type="text/javascript">

        function validarVacio(inputElement, labelError, mensaje) {
            const errorElement = document.getElementById(labelError);
            const inputValue = inputElement.value.trim();

            if (inputValue !== '') {
                errorElement.textContent = '';
            } else {
                errorElement.textContent = mensaje;
            }
        }

    </script>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">CREACIÓN DE DOCUMENTO ANEXO</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblDocAnexo" runat="server" Text="Documento anexo:" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtDocAnexo" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorDocAnexo" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNomDocAnexo" runat="server" Text="Nombre documento: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNomDocAnexo" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorNomDocAnexo','El campo es obligatorio')"
                        onblur="validarVacio(this, 'errorNomDocAnexo', 'El campo es obligatorio')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNomDocAnexo" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnRegistrar" runat="server" Text="Registrar" CssClass="miBoton btnRegistrar" />
                    <asp:Button ID="btnEliminar" runat="server" Text="Eliminar" CssClass="miBoton btnEliminar" Visible="false" />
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
                    <asp:HiddenField ID="hdfDocAnexo" runat="server" Value="0" />
                </td>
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

