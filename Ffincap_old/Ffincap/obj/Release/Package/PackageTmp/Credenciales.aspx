<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="Credenciales.aspx.vb" Inherits="Ffincap.Credenciales" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <script type="text/javascript">

        function validarVacio(inputElement, labelError, mensaje) {
            const errorElement = document.getElementById(labelError);
            const inputValue = inputElement.value.trim();

            if (inputValue !== '') {
                //console.log('bien');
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
            <h2 class="titulo-form">CREACIÓN DE CREDENCIALES CORREO</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblAfp" runat="server" Text="ID:" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtAfp" runat="server" AutoPostBack="true" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorAfp" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblCorreo" runat="server" Text="Correo: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtCorreo" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorNombreDescripcion','El campo es obligatorio')"
                        onblur="validarVacio(this, 'errorNombreDescripcion', 'El campo es obligatorio')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNombreDescripcion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

           <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblClave" runat="server" Text="tenantId: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtClave" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorPrefijo','El campo es obligatorio')"
                        onblur="validarVacio(this, 'errorPrefijo', 'El campo es obligatorio')"
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label ID="errorPrefijo" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblHost" runat="server" Text="clientId: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtHost" runat="server" CssClass="textBoxIngresoDatos"
                         oninput="validarVacio(this, 'errorPrefijo','El campo es obligatorio')"
                         onblur="validarVacio(this, 'errorPrefijo', 'El campo es obligatorio')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorSeclot" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
                            <tr>
                    <td class="primeraColumna">
                        <asp:Label ID="lblPuerto" runat="server" Text="clientSecret: *" CssClass="fijoLabel" />
                    </td>
                    <td>
                        <asp:TextBox ID="TxtPuerto" runat="server" CssClass="textBoxIngresoDatos"
                            oninput="validarNumeros(this, 'errorSeclot', 'El campo es obligatorio', 'El campo solo permite números')"
                            onblur="validarNumeros(this, 'errorSeclot', 'El campo es obligatorio', 'El campo solo permite números')"
                            />
                    </td>
                </tr>
                <tr>
                    <td class="primeraColumna">
                    </td>
                    <td>
                        <asp:Label Id="Label2" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                    </td>
                </tr>

                        <tr>
    <td class="primeraColumna">
        <asp:Label ID="lblMetodo" runat="server" Text="metodo: *" CssClass="fijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="TxtMetodo" runat="server" CssClass="textBoxIngresoDatos"
            oninput="validarNumeros(this, 'errorSeclot', 'El campo es obligatorio', 'El campo solo permite números')"
            onblur="validarNumeros(this, 'errorSeclot', 'El campo es obligatorio', 'El campo solo permite números')"
            />
    </td>
</tr>
<tr>
    <td class="primeraColumna">
    </td>
    <td>
        <asp:Label Id="Label3" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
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
                    <asp:HiddenField ID="hdfAfps" runat="server" Value="0" />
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

