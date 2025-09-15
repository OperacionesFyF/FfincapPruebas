<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarEmpresas.aspx.vb" Inherits="Ffincap.RegistrarEmpresas" %>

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

        function validarNumeros(inputElement, labelError, mensajeUno, mensajeDos) {
            const errorElement = document.getElementById(labelError);
            const inputValue = inputElement.value.trim();

            if (inputValue === "") {
                errorElement.textContent = mensajeUno;
            } else if (!/^[0-9]+$/.test(inputValue)) {
                errorElement.textContent = mensajeDos;
            } else {
                errorElement.textContent = '';
            }
        }

    </script>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">CREACIÓN DE EMPRESA</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNit" runat="server" Text="Nit:" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtNit" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarNumeros(this, 'errorNit', 'El campo es obligatorio', 'El campo solo permite números')"
                        onblur="validarNumeros(this, 'errorNit', 'El campo es obligatorio', 'El campo solo permite números')"
                        />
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
                <td class="primeraColumna">
                    <asp:Label ID="lblNombreEmpresa" runat="server" Text="Nombre: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNombreEmpresa" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorNombreEmpresa', 'El campo es obligatorio')"
                        onblur="validarVacio(this, 'errorNombreEmpresa', 'El campo es obligatorio')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNombreEmpresa" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNombreFirma" runat="server" Text="Nombre firma: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNombreFirma" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorNombreFirma', 'El campo es obligatorio')"
                        onblur="validarVacio(this, 'errorNombreFirma', 'El campo es obligatorio')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNombreFirma" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblDescar" runat="server" Text="Descar: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtDescar" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorDescar', 'El campo es obligatorio')"
                        onblur="validarVacio(this, 'errorDescar', 'El campo es obligatorio')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorDescar" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblCodEmpresa" runat="server" Text="Código empresa: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtCodEmpresa" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarNumeros(this, 'errorCodEmpresa', 'El campo es obligatorio', 'El campo solo permite números')"
                        onblur="validarNumeros(this, 'errorCodEmpresa', 'El campo es obligatorio', 'El campo solo permite números')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorCodEmpresa" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>


                            <tr>
                    <td class="primeraColumna">
                        <asp:Label ID="lblCodEmp" runat="server" Text="ARL: *" CssClass="fijoLabel" Visible="false" />

                    </td>
                    <td>
                        <asp:Label ID="lblCodEmpValor" 
               runat="server" 
               CssClass="textBoxIngresoDatos" 
               Visible="false" />

                    </td>
                </tr>
                <tr>
                    <td class="primeraColumna">
                    </td>
                    <td>
                        <asp:Label Id="errorCodEmp" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                    </td>
                </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnRegistrar" runat="server" Text="Registrar" CssClass="miBoton btnRegistrar" />
                    <asp:Button ID="btnEliminar" runat="server" Text="Eliminar" CssClass="miBoton btnEliminar" Visible="false" />
                     <asp:Button ID="btnHisArl" runat="server" Text="Actualizar Arl " CssClass="miBoton btnNueEps" Visible="false" />
                    <asp:Button ID="btnRegistrarArl" runat="server" Text="Registrar Arl " CssClass="miBoton btnNueEps"  Visible="false" />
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
                    <asp:HiddenField ID="hdfNit" runat="server" Value="0" />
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