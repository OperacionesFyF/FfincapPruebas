<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarUsuarios.aspx.vb" Inherits="Ffincap.RegistrarUsuarios" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>



        <style>
.chkOpciones-container {
    width: 300px;
    border: 1px solid #ccc;
    border-radius: 8px;
    background-color: #f9f9f9;
    box-shadow: inset 0 1px 3px rgba(0, 0, 0, 0.1);
    display: flex;
    flex-direction: column;
}

/* Buscador dentro del recuadro */
.search-input-inside {
    border: none;
    border-bottom: 1px solid #ddd;
    padding: 8px 10px;
    font-size: 14px;
    outline: none;
    background-color: #f9f9f9;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    box-sizing: border-box;
}

/* Scroll de las opciones */
.chkOpciones-scroll {
    max-height: 150px;
    overflow-y: auto;
    padding: 10px;
}

.chkOpcionesList {
    list-style-type: none;
    padding: 0;
    margin: 0;
}

.chkOpcionesList li {
    margin-bottom: 6px;
    font-size: 14px;
    color: #333;
}

.chkOpcionesList li input[type="checkbox"] {
    margin-right: 8px;
    transform: scale(1.1);
    cursor: pointer;
}

    </style>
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
        document.addEventListener('DOMContentLoaded', function () {
            const searchInput = document.getElementById('searchOpciones');
            searchInput.addEventListener('input', function () {
                const filter = searchInput.value.toLowerCase();
                const listItems = document.querySelectorAll('#<%= chkEmpresas.ClientID %> li');

            listItems.forEach(function (li) {
                const label = li.textContent.trim().toLowerCase();
                if (label.includes(filter)) {
                    li.style.display = '';
                } else {
                    li.style.display = 'none';
                }
            });
        });
            });
    </script>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">CREACIÓN DE USUARIO</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblEmail" runat="server" Text="Email:" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtEmail" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorEmail', 'El campo es obligatorio')" 
                        onblur="validarVacio(this, 'errorEmail', 'El campo es obligatorio')" 
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorEmail" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNombre" runat="server" Text="Nombres y apellidos: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNombre" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorNombre', 'El campo es obligatorio')" 
                        onblur="validarVacio(this, 'errorNombre', 'El campo es obligatorio')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNombre" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblTelefono" runat="server" Text="Teléfono: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtTelefono" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarNumeros(this, 'errorTelefono', 'El campo es obligatorio', 'El campo solo permite números')" 
                        onblur="validarNumeros(this, 'errorTelefono', 'El campo es obligatorio', 'El campo solo permite números')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTelefono" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblPerfil" runat="server" Text="Perfil: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList ID="ddlPerfil" CssClass="textBoxIngresoDatos" runat="server"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorPerfil" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblCodEmp" runat="server" Text="Empresa: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList ID="ddlCodEmp" CssClass="textBoxIngresoDatos" runat="server"/>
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
                <td class="primeraColumna">
                    <asp:Label ID="lblEstado" runat="server" Text="Estado: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:CheckBox ID="checkActivo" runat="server"  Text="Activo"/>
                    <asp:CheckBox ID="checkInactivo" runat="server"  Text="Inactivo"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorEstado" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
            <td class="primeraColumna">
                <asp:Label ID="lblEstadoDFA" runat="server" Text="Doble autentificacion: *" CssClass="fijoLabel" />
            </td>
            <td>
                <asp:CheckBox ID="checkActivoDFA" runat="server"  Text="Activo"/>
                <asp:CheckBox ID="checkInactivoDFA" runat="server"  Text="Inactivo"/>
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
        <asp:Label ID="lblEmpresas" runat="server" Text="Menu: *" CssClass="fijoLabel" Visible="false"/>
    </td>
    <td>
        <asp:Panel ID="pnlEmpresas" runat="server" CssClass="chkOpciones-container" Style="width: 500px;" Visible="false">
            <input type="text" id="searchOpciones" placeholder="Buscar opción..." class="search-input-inside" style="width: 100%;" />
            <div class="chkOpciones-scroll" style="max-height: 200px; overflow-y: auto;">
                <asp:CheckBoxList ID="chkEmpresas" runat="server" RepeatDirection="Vertical" RepeatLayout="UnorderedList" CssClass="chkOpcionesList" />
            </div>
        </asp:Panel>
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
                    <asp:HiddenField ID="hdfUsuario" runat="server" Value="0" />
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
