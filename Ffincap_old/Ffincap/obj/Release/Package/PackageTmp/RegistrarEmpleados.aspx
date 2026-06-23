<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarEmpleados.aspx.vb" Inherits="Ffincap.RegistrarEmpleados" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>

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
            <h2 class="titulo-form">CREACIÓN DE EMPLEADO</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="15%">
                    <asp:Label ID="lblNit" runat="server" Text="Nit empresa: *" CssClass="fijoLabel"/>
                </td>
                <td width="35%">
                    <asp:DropDownList class="seleccion" ID="ddlNit" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
                <td class="primeraColumna" width="15%">
                    <asp:Label ID="lblCentroCostos" runat="server" Text="Centro costos: " CssClass="fijoLabel"/>
                </td>
                <td width="35%">
                    <asp:TextBox ID="txtCentroCostos" runat="server" type="number" CssClass="textBoxIngresoDatos"  
                    oninput="validarNumeros(this, 'errorCentroCostos', '', 'El campo solo permite números')" 
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="25%" >
                </td>
                <td width="25%">
                    <asp:Label Id="errorNit" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="25%">
                </td>
                <td width="25%">
                    <asp:Label Id="errorCentroCostos" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblTipoIdentificacion" runat="server" Text="Tipo identificación: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList class="seleccion" ID="ddlTipoIdentificacion" runat="server" CssClass="textBoxIngresoDatos"/>
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblCargo" runat="server" Text="Cargo: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtCargo" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTipoIdentificacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorCargo" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumIdentificacion" runat="server" Text="Número identificación: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumIdentificacion" runat="server" type="number" CssClass="textBoxIngresoDatos"
                        oninput="validarNumeros(this, 'errorIdentificacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                        onblur="validarNumeros(this, 'errorIdentificacion', 'El campo es obligatorio', 'El campo solo permite números')"
                        />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblTurno" runat="server" Text="Turno: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtTurno" runat="server" type="number" CssClass="textBoxIngresoDatos" 
                    oninput="validarNumeros(this, 'errorTurno', '', 'El campo solo permite números')" 
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorIdentificacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTurno" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNombre" runat="server" Text="Nombre completo: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNombre" runat="server" CssClass="textBoxIngresoDatos" 
                        oninput="validarVacio(this, 'errorNombre', 'El campo es obligatorio')" 
                        onblur="validarVacio(this, 'errorNombre', 'El campo es obligatorio')"
                        />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblCodigoEps" runat="server" Text="EPS: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList class="seleccion" ID="ddlEps" runat="server" CssClass="textBoxIngresoDatos"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNombre" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorCodigoEps" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblFecNacimiento" runat="server" Text="Fecha nacimiento: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtFecNacimiento" runat="server" type="date" CssClass="textBoxIngresoDatos" />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblCodigoArl" runat="server" Text="ARL: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList class="seleccion" ID="ddlArl" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorFecNacimiento" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorArl" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblTipoEmpleado" runat="server" Text="Tipo empleado: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList class="seleccion" ID="ddlTipoEmpleado" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblCodigoAfp" runat="server" Text="AFP: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList class="seleccion" ID="ddlAfp" runat="server" CssClass="textBoxIngresoDatos"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTipoEmpleado" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorCodigoAfp" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumCarnet" runat="server" Text="Número carnet: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCarnet" runat="server" type="number" CssClass="textBoxIngresoDatos" 
                    oninput="validarNumeros(this, 'errorNumCarnet', 'El campo es obligatorio', 'El campo solo permite números')" 
                    onblur="validarNumeros(this, 'errorNumCarnet', 'El campo es obligatorio', 'El campo solo permite números')"
                    />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblDireccion" runat="server" Text="Dirección: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtDireccion" runat="server" CssClass="textBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNumCarnet" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorDireccion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblArea" runat="server" Text="Área: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList class="seleccion" ID="ddlArea" runat="server" CssClass="textBoxIngresoDatos"/>
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblCelular" runat="server" Text="Celular: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtCelular" runat="server" CssClass="textBoxIngresoDatos" 
                    oninput="validarNumeros(this, 'errorCelular', '', 'El campo solo permite números')" 
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorArea" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorCelular" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblFecIngreso" runat="server" Text="Fecha ingreso: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtFecIngreso" runat="server" type="date" CssClass="textBoxIngresoDatos" />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblTelefono" runat="server" Text="Teléfono: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtTelefono" runat="server" CssClass="textBoxIngresoDatos" 
                    oninput="validarNumeros(this, 'errorTelefono', '', 'El campo solo permite números')" 
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorFecIngreso" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorTelefono" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblIbc" runat="server" Text="IBC: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtIbc" runat="server" type="number" CssClass="textBoxIngresoDatos" 
                    oninput="validarNumeros(this, 'errorIbc', '', 'El campo solo permite números')" 
                    />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblRegistrarEps" runat="server" Text="Registrar EPS: " CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:Button ID="btnRegistrarEps" runat="server" Text="Registrar" CssClass="miBoton btnNueEps"  />
                </td> 
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorIbc" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblEmail" runat="server" Text="Email: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtEmail" runat="server" type="text" CssClass="textBoxIngresoDatos" />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblHistoricoEps" runat="server" Text="Historico EPS: " CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:Button ID="btnHisEps" runat="server" Text="Actualizar" CssClass="miBoton btnNueEps" Visible="false" />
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
                <td colspan="2">
                    <asp:Button ID="btnRegistrar" runat="server" Text="Registrar" CssClass="miBoton btnRegistrar" />
                    <asp:Button ID="btnEliminar" runat="server" Text="Eliminar" CssClass="miBoton btnEliminar" Visible="false" />
                    <asp:Button ID="btnRegresar" runat="server" Text="Regresar " CssClass="miBoton btnRegistrar" Visible="false" />
                    <asp:Button ID="btnRegresarDos" runat="server" Text="Regresar " CssClass="miBoton btnRegistrar" Visible="false" />
                    <asp:Button ID="btnRegresarTres" runat="server" Text="Regresar " CssClass="miBoton btnRegistrar" Visible="false" />
                  <asp:Button ID="btnRegresarCuatro" runat="server" Text="Regresar " CssClass="miBoton btnRegistrar" Visible="false" />
                    <asp:Button ID="btnNuevoRegistro" runat="server" Text="Registrar nuevo" CssClass="miBoton btnRegistrar" Visible="false" Width="100px" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:HiddenField ID="hdfEmpleado" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfCargaIncap" runat="server" Value="" />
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
