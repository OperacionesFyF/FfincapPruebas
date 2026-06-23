<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarPerfiles.aspx.vb" Inherits="Ffincap.RegistrarPerfiles" %>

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
                const listItems = document.querySelectorAll('#<%= chkOpciones.ClientID %> li');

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
            <h2 class="titulo-form">CREACIÓN DE PERFIL</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblCodPerfil" runat="server" Text="Código perfil: *" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtCodPerfil" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarNumeros(this, 'errorEstado', 'El campo es obligatorio', 'El campo solo permite un número')" 
                        onblur="validarNumeros(this, 'errorEstado', 'El campo es obligatorio', 'El campo solo permite un número')"
                        />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorCodPerfil" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblPerfil" runat="server" Text="Nombre perfil: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtPerfil" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorPerfil', 'El campo es obligatorio')"
                        onblur="validarVacio(this, 'errorPerfil', 'El campo es obligatorio')"
                        />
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
                    <asp:Label ID="lblEstado" runat="server" Text="Estado: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtEstado" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarNumeros(this, 'errorEstado', 'El campo es obligatorio', 'El campo solo permite un número')" 
                        onblur="validarNumeros(this, 'errorEstado', 'El campo es obligatorio', 'El campo solo permite un número')" 
                        />
                </td>
            </tr>
<tr>
    <td class="primeraColumna">
        <asp:Label ID="lblchkOpciones" runat="server" Text="Opciones: *" CssClass="fijoLabel" />
    </td>
    <td>
        <div class="chkOpciones-container">
            <input type="text" id="searchOpciones" placeholder="Buscar opción..." class="search-input-inside" />
            <div class="chkOpciones-scroll">
                <asp:CheckBoxList ID="chkOpciones" runat="server" RepeatDirection="Vertical" RepeatLayout="UnorderedList" CssClass="chkOpcionesList" />
            </div>
        </div>
    </td>
</tr>

               <tr>
    <td class="primeraColumna">
        <asp:Label ID="lblHoraInicio" runat="server" Text="Hora Inicio: *" CssClass="fijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtHoraInicio" runat="server" CssClass="textBoxIngresoDatos" 
            TextMode="Time"
            oninput="validarVacio(this, 'errorHoraInicio', 'El campo es obligatorio')"
            onblur="validarHora(this, 'errorHoraInicio')" />
        <asp:Label ID="errorHoraInicio" runat="server" CssClass="mensajeError" Visible="false" />
    </td>
</tr>

<tr>
    <td class="primeraColumna">
        <asp:Label ID="lblHoraFin" runat="server" Text="Hora Fin: *" CssClass="fijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtHoraFin" runat="server" CssClass="textBoxIngresoDatos" 
            TextMode="Time"
            oninput="validarVacio(this, 'errorHoraFin', 'El campo es obligatorio')"
            onblur="validarHoraFin(this, 'errorHoraFin', 'txtHoraInicio')" />
        <asp:Label ID="errorHoraFin" runat="server" CssClass="mensajeError" Visible="false" />
    </td>
</tr>
<!-- Días de la semana -->
<tr>
    <td class="primeraColumna" style="vertical-align: top;">
        <asp:Label ID="lblDias" runat="server" Text="Días: *" CssClass="fijoLabel" />
    </td>
    <td>
        <table style="border: none; width: 100%;">
            <tr>
                <td style="border: none; width: 14%;">
                    <asp:CheckBox ID="chkLunes" runat="server" Text="Lunes" CssClass="checkboxDia" />
                </td>
                <td style="border: none; width: 14%;">
                    <asp:CheckBox ID="chkMartes" runat="server" Text="Martes" CssClass="checkboxDia" />
                </td>
                <td style="border: none; width: 14%;">
                    <asp:CheckBox ID="chkMiercoles" runat="server" Text="Miércoles" CssClass="checkboxDia" />
                </td>
                <td style="border: none; width: 14%;">
                    <asp:CheckBox ID="chkJueves" runat="server" Text="Jueves" CssClass="checkboxDia" />
                </td>
                <td style="border: none; width: 14%;">
                    <asp:CheckBox ID="chkViernes" runat="server" Text="Viernes" CssClass="checkboxDia" />
                </td>
                <td style="border: none; width: 14%;">
                    <asp:CheckBox ID="chkSabado" runat="server" Text="Sábado" CssClass="checkboxDia" />
                </td>
                <td style="border: none; width: 14%;">
                    <asp:CheckBox ID="chkDomingo" runat="server" Text="Domingo" CssClass="checkboxDia" />
                </td>
            </tr>
            <tr>
                <td colspan="7" style="border: none; padding-top: 5px;">
                    <asp:Label ID="errorDias" runat="server" CssClass="mensajeError" Visible="false" 
                        Text="Debe seleccionar al menos un día" />
                </td>
            </tr>
        </table>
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
                    <asp:HiddenField ID="hdfPerfil" runat="server" Value="0" />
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