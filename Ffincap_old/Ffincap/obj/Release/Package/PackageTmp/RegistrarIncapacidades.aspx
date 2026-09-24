<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarIncapacidades.aspx.vb" Inherits="Ffincap.RegistrarIncapacidades" EnableEventValidation="false" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>
    <script type="text/javascript">

        /*window.onload = function () {
            filtrarOriEnfermedad();
        };*/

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

        function filtrarOriEnfermedad() {

            var ddlOriEnfermedad = document.getElementById("<%= ddlOriEnfermedad.ClientID %>");
            var ddlTipoContin = document.getElementById("<%= ddlTipoContin.ClientID %>");
            var ddlTramite = document.getElementById("<%= ddlTramite.ClientID %>");
            var selectedValue = ddlOriEnfermedad.value;

            for (var i = 0; i < ddlTipoContin.options.length; i++) {
                ddlTipoContin.options[i].style.display = 'block';
            }

            for (var i = 0; i < ddlTramite.options.length; i++) {
                ddlTramite.options[i].style.display = 'block';
            }

            if (selectedValue === 'PROFESIONAL') {
                var mostrarOpciones = ['Enfermedad Profesional', 'Accidente de Trabajo'];
                for (var i = 0; i < ddlTipoContin.options.length; i++) {
                    if (mostrarOpciones.indexOf(ddlTipoContin.options[i].value) === -1) {
                        ddlTipoContin.options[i].style.display = 'none';
                    }
                }

                for (var i = 0; i < ddlTipoContin.options.length; i++) {
                    if (ddlTipoContin.options[i].style.display !== 'none') {
                        ddlTipoContin.selectedIndex = i;
                        break;
                    }
                }

                var mostrarOpcionesDos = ['Incapacidad'];
                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (mostrarOpcionesDos.indexOf(ddlTramite.options[i].value) === -1) {
                        ddlTramite.options[i].style.display = 'none';
                    }
                }

                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (ddlTramite.options[i].style.display !== 'none') {
                        ddlTramite.selectedIndex = i;
                        break;
                    }
                }
            } else if (selectedValue === "COMUN") {
                var mostrarOpciones = ['General', 'Accidente de Transito', 'Maternidad', 'Paternidad'];
                for (var i = 0; i < ddlTipoContin.options.length; i++) {
                    if (mostrarOpciones.indexOf(ddlTipoContin.options[i].value) === -1) {
                        ddlTipoContin.options[i].style.display = 'none';
                    }
                }

                for (var i = 0; i < ddlTipoContin.options.length; i++) {
                    if (ddlTipoContin.options[i].style.display !== 'none') {
                        ddlTipoContin.selectedIndex = i;
                        break;
                    }
                }

                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (ddlTramite.options[i].style.display !== 'none') {
                        ddlTramite.selectedIndex = i;
                        break;
                    }
                }
            }
        }

        function filtrarTipoContin() {

            var ddlOriEnfermedad = document.getElementById("<%= ddlOriEnfermedad.ClientID %>");
            var ddlTipoContin = document.getElementById("<%= ddlTipoContin.ClientID %>");
            var ddlTramite = document.getElementById("<%= ddlTramite.ClientID %>");
            var selectedValue = ddlTipoContin.value;

            for (var i = 0; i < ddlTramite.options.length; i++) {
                ddlTramite.options[i].style.display = 'block';
            }

            if (selectedValue === 'Maternidad') {
                var mostrarOpciones = ['Licencia de Maternidad'];
                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (mostrarOpciones.indexOf(ddlTramite.options[i].value) === -1) {
                        ddlTramite.options[i].style.display = 'none';
                    }
                }

                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (ddlTramite.options[i].style.display !== 'none') {
                        ddlTramite.selectedIndex = i;
                        break;
                    }
                }

            } else if (selectedValue === "Paternidad") {
                var mostrarOpciones = ['Licencia de Paternidad'];
                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (mostrarOpciones.indexOf(ddlTramite.options[i].value) === -1) {
                        ddlTramite.options[i].style.display = 'none';
                    }
                }

                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (ddlTramite.options[i].style.display !== 'none') {
                        ddlTramite.selectedIndex = i;
                        break;
                    }
                }

            } else {
                var mostrarOpciones = ['Incapacidad'];
                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (mostrarOpciones.indexOf(ddlTramite.options[i].value) === -1) {
                        ddlTramite.options[i].style.display = 'none';
                    }
                }

                for (var i = 0; i < ddlTramite.options.length; i++) {
                    if (ddlTramite.options[i].style.display !== 'none') {
                        ddlTramite.selectedIndex = i;
                        break;
                    }
                }

            }

        }


    </script>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="SegundaCajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">&nbsp;INCAPACIDAD</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumRadicado" runat="server" Text="Número radicado: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumRadicado" runat="server" CssClass="SeguTextBoxIngresoDatos"  
                    oninput="validarNumeros(this, 'errorNumRadicado', 'El campo es obligatorio', 'El campo solo permite números')" 
                    onblur="validarNumeros(this, 'errorNumRadicado', 'El campo es obligatorio', 'El campo solo permite números')"
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiagnostico" runat="server" Text="Diagnóstico: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlDiagnostico" runat="server" CssClass="textBoxIngresoDatos"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumIdenMedico" runat="server" Text="Núm. identi. médico:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumIdenMedico" runat="server" CssClass="SeguTextBoxIngresoDatos"  
                    oninput="validarNumeros(this, 'errorNumIdenMedico', '', 'El campo solo permite números')" 
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumRadicado" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorDiagnostico" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumIdenMedico" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNit" runat="server" Text="Nit:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNit" runat="server" CssClass="textBoxDatosIngreso" ReadOnly="true" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblEps" runat="server" Text="EPS:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtEps" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNomMedico" runat="server" Text="Nombre médico: " CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNomMedico" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorNit" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorEps" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorNomMedico" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumIdentificacion" runat="server" Text="Núm. identificación: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumIdentificacion" runat="server" CssClass="SeguTextBoxIngresoDatos" AutoPostBack="True" ontextchanged="Usuario_TextChanged"
                    oninput="validarNumeros(this, 'errorNumIdentificacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                    onblur="validarNumeros(this, 'errorNumIdentificacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblAfp" runat="server" Text="AFP:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtAfp" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblRMMedico" runat="server" Text="R. M. médico: " CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtRMMedico" runat="server"  CssClass="SeguTextBoxIngresoDatos" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumIdentificacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorAfp" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorRMMedico" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNombre" runat="server" Text="Nombre:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNombre" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblArl" runat="server" Text="ARL:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtArl" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumTelMedico" runat="server" Text="Núm. Tel. médico: " CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumTelMedico" runat="server"  CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorNombre" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorArl" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumTelMedico" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFF" runat="server" Text="Fecha F & F: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFF" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos"  
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblOriEnfermedad" runat="server" Text="Origen enfermedad: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlOriEnfermedad" runat="server" CssClass="textBoxIngresoDatos" AutoPostBack="true" OnSelectedIndexChanged="ddlOriEnfermedad_IndexChanged" />

                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblValIncap" runat="server" Text="Valor incapacidad: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtValIncap" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos"  
                    oninput="validarNumeros(this, 'errorValIncap', 'El campo es obligatorio', 'El campo solo permite números')" 
                    onblur="validarNumeros(this, 'errorValIncap', 'El campo es obligatorio', 'El campo solo permite números')"
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorFecFF" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorOriEnfermedad" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorValIncap" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecRecEmp" runat="server" Text="Fecha rec. empresa: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecRecEmp" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos"  
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoContin" runat="server" Text="Tipo contingencia: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlTipoContin" runat="server" CssClass="textBoxIngresoDatos" AutoPostBack="true" OnSelectedIndexChanged="ddlOriConting_IndexChanged" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumDocEnt" runat="server" Text="Núm. Doc. Entrega.: " CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumDocEnt" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False"/>
                </td>
                
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorFecRecEmp" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorTipoContin" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumDocEnt" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecInicia" runat="server" Text="Fecha inicia: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecInicia" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" AutoPostBack="True" ontextchanged="Fecha_Inici_Fin_Changed" 
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoAte" runat="server" Text="Tipo atención: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlTipoAte" runat="server" CssClass="textBoxIngresoDatos" AutoPostBack="false" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDocumentos" runat="server" Text="Documentos anexos: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%" >
                    <asp:Panel ID="scrollContainer" runat="server" class="container SeguTextBoxIngresoDatos" style="height: 30px; overflow-y: auto; scroll-behavior: smooth;">
                        <asp:CheckBox ID="checkIncapacidad" runat="server" Text=" Incapacidad" style="height: 3px"/><br />
                        <asp:CheckBox ID="checkHisClinica" runat="server" Text=" Historia clinica" style="height: 3px"/><br />
                        <asp:CheckBox ID="checkFotocCedula" runat="server" Text=" Fotocopia cédula" style="height: 3px"/><br />
                        <asp:CheckBox ID="checkCerRecNacido" runat="server" Text=" Certificado recien nacido" style="height: 3px" /><br />
                        <asp:CheckBox ID="checkRegCivNacido" runat="server" Text=" Registro civil nacido" style="height: 3px"/><br />
                        <asp:CheckBox ID="checkOtros" runat="server" Text=" Otros" style="height: 3px" /><br />
                    </asp:Panel>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorFecInicia" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorTipoAte" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFinal" runat="server" Text="Fecha final: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFinal" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" AutoPostBack="True" ontextchanged="Fecha_Inici_Fin_Changed"   
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTramite" runat="server" Text="Trámite: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlTramite" runat="server" CssClass="textBoxIngresoDatos" AutoPostBack="false" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblObservacion" runat="server" Text="Observaciones: " CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtObservacion" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                </td>
                
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorFecFinal" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorTramite" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorObservacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiasInc" runat="server" Text="Dias incapacidad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDiasInc" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblProrroga" runat="server" Text="Prorroga: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlProrroga" type="text" runat="server" CssClass="textBoxIngresoDatos">
                        <asp:ListItem Text="N" Value="N" />
                        <asp:ListItem Text="S" Value="S" />
                    </asp:DropDownList>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecRadEps" runat="server" Text="Fecha radicac. EPS: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecRadEps" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="false"  
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorDiasInc" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorProrroga" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorFecRadEps" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecCausacion" runat="server" Text="Fecha causación: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecCausacion" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" AutoPostBack="True" ontextchanged="Fecha_Causacion_Changed" 
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecCamSis" runat="server" Text="Fecha camb. sistem.:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecCamSis" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="false" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumIncEps" runat="server" Text="Número radicac. EPS: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumIncEps" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="false"
                    oninput="validarVacio(this, 'errorNumIncEps', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorNumIncEps', 'El campo es obligatorio')"
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorFecCausacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumIncEps" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            
            <!-- Estado de devolución -->
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblCausalDevol" runat="server" Text="Causal devolución: *" CssClass="SeguFijoLabel" Visible="false"/>
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlCausalDevol" runat="server" CssClass="textBoxIngresoDatos" Visible="false" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblObservacionesUno" runat="server" Text="Observaciones:" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtObservacionesUno" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Visible="false" 
                    oninput="validarVacio(this, 'errorNumIncEps', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorNumIncEps', 'El campo es obligatorio')"
                    />
                </td>
                <td class="primeraColumna" width="13%">
                </td>
                <td width="21%">
                </td>
            </tr>
                <tr>
                    <td class="primeraColumna" width="15%" >
                    </td>
                    <td width="15%">
                        <asp:Label Id="errorCausalDevol" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false"/>
                    </td>
                    <td class="primeraColumna" width="15%">
                    </td>
                    <td width="15%">
                    </td>
                    <td class="primeraColumna" width="15%">
                    </td>
                    <td width="15%" >
                        <asp:Label Id="errorObservacionesUno" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false"/>
                    </td>
                </tr>
            
            <!-- Estado de rechazo -->
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblCausalRechazo" runat="server" Text="Causal rechazo: *" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:DropDownList class="seleccion" ID="ddlCausalRechazo" runat="server" CssClass="textBoxIngresoDatos" Visible="false"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblOservacionesDos" runat="server" Text="Observaciones:" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtOservacionesDos" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Visible="false" 
                    oninput="validarVacio(this, 'errorOservacionesDos', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorOservacionesDos', 'El campo es obligatorio')"
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecRtaEpsAct" runat="server" Text="Fec cambio estado:" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecRtaEpsAct" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Visible="false" 
                    />
                </td>
            </tr>
            <tr >
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorCausalRechazo" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false" />
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorOservacionesDos" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false" />
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorFecRtaEpsAct" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false" />
                </td>
            </tr>
           <!-- Estado de autorizada para pago, autorizada sin pago -->
            <tr class="SeccionPagos" >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumDiasRec" runat="server" Text="Núm. Días rec: *" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumDiasRec" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Visible="false" AutoPostBack="True" ontextchanged="DiasAutorizados_TextChanged" 
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblValorAprobado" runat="server" Text="Valor aprobado: *" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtValorAprobado" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Visible="false" 
                        oninput="validarNumeros(this, 'errorValorAprobado', 'El campo es obligatorio', 'El campo solo permite números')" 
                        onblur="validarNumeros(this, 'errorValorAprobado', 'El campo es obligatorio', 'El campo solo permite números')"
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumAutPago" runat="server" Text="Num. Aut. Pago: *" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumAutPago" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Visible="false" 
                    oninput="validarVacio(this, 'errorNumAutPago', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorNumAutPago', 'El campo es obligatorio')"
                    />
                </td>
                
            </tr>
            <tr class="SeccionPagos" >
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumDiasRec" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false" />
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorValorAprobado" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false" />
                </td>
                <td class="primeraColumna" width="15%">
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumAutPago" runat="server" CssClass="mensajeError" ClientIDMode="Static" Visible="false" />
                </td>
            </tr>
            <tr class="SeccionPagos" >
                <td class="primeraColumna" width="13%" >
                    <asp:Label ID="lblFechaCobro" runat="server" Text="Fecha cobro: *" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFechaCobro" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Visible="false"   
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblObservacionesTres" runat="server" Text="Observaciones:" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtObservacionesTres" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Visible="false" 
                    oninput="validarVacio(this, 'errorObservacionesTres', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorObservacionesTres', 'El campo es obligatorio')"
                    />
                </td>                
                <td colspan="2"></td>
            </tr>
            <tr class="SeccionPagos" >
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorFechaCobro" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorObservacionesTres" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td colspan="2"></td>
            </tr>

            <!-- Pantalla de pagos -->
            <tr class="SeccionPagos" >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumComproPago" runat="server" Text="Núm compr pago:" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumComproPago" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Visible="false" 
                    oninput="validarVacio(this, 'errorNumComproPago', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorNumComproPago', 'El campo es obligatorio')"
                    />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFechaPagoLis" runat="server" Text="Fecha pago: *" CssClass="SeguFijoLabel" Visible="false" />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFechaPagoLis" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Visible="false"   />
                </td>
                <td colspan="2"></td>
            </tr>
            <tr class="SeccionPagos" >
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorNumComproPago" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td class="primeraColumna" width="15%" >
                </td>
                <td width="15%">
                    <asp:Label Id="errorFechaPagoLis" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
                <td colspan="2"></td>
            </tr>

            <tr>
                <td colspan="2">
                    <asp:Button ID="btnRegistrar" runat="server" Text="Registrar" CssClass="miBoton btnRegistrar" />
                    <asp:Button ID="btnPendiente" runat="server" Text="Pendiente" CssClass="miBoton btnPendiente" OnClientClick="return mostrarModalPendiente();" />
                    <asp:Button ID="btnEliminar" runat="server" Text="Eliminar" CssClass="miBoton btnEliminar" Visible="false" />
                    <asp:Button ID="btnActualizar" runat="server" Text="Actualizar" CssClass="miBoton btnActualizar" Visible="false" />
                    <asp:Button ID="btnRegisNuevo" runat="server" Text="Nuevo" CssClass="miBoton btnRegistrar" Visible="false" />
                    <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar" Visible="false" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:HiddenField ID="hdfNumRad" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNumRadicado" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfEstadoIncapacidad" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNitSesion" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNombreGestion" runat="server" Value="0" />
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

        <!-- Historial de pagos -->

        <table class="datagridListado" width="100%" >
            <tr>
                <td align="center">
                    <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="9" CssClass="Grilla" DataKeyNames="NUMRAD,IDPAGO" 
                        ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="5" Width="50%" AllowPaging="True" 
                        OnPageIndexChanging="grdConfi_PageIndexChanging">
                        <AlternatingRowStyle CssClass="alt" />
                        <Columns>
                            <asp:BoundField DataField="NUMRAD" Visible="False" />
                            <asp:BoundField DataField="IDPAGO" HeaderText="IDPAGO" SortExpression="IDPAGO" Visible="False" />
                            <asp:BoundField DataField="NUMDIAREC" HeaderText="Número días reconocodidos">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:BoundField DataField="VALAPR" HeaderText="Valor aprobado" DataFormatString="{0:n0}">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:BoundField DataField="NUMAUTPAG" HeaderText="Autoriza pago">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:BoundField DataField="FECCOB" HeaderText="Fecha cobro" DataFormatString="{0:dd/MM/yyyy}">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:BoundField DataField="OBSERV" HeaderText="Observación">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:BoundField DataField="FECPAG" HeaderText="Fecha pago" DataFormatString="{0:dd/MM/yyyy}">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:BoundField DataField="NUMCOMPAG" HeaderText="Comprobante Pago">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:BoundField DataField="ESTADO" HeaderText="Estado">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                            <asp:TemplateField HeaderText="Ajustar Pago">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttDetalleSeleccion_Click"  />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField> 
                        </Columns>
                        <FooterStyle CssClass="footer" />
                        <HeaderStyle HorizontalAlign="Center" />
                        <PagerStyle CssClass="pgr"/>
                        <RowStyle HorizontalAlign="Left" />
                    </asp:GridView>

                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Image ID="imgErrorDos" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="20px" Visible="false" />
                    <asp:Label ID="lblErrorDos" runat="server" CssClass="errorPersonalizado" Width="100%" Visible="false" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Image ID="imgAdvertenciaDos" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" Height="20px" Visible="false" />
                    <asp:Label ID="lblAdvertenciaDos" runat="server" CssClass="advertenciaPersonalizado" Width="100%" Visible="false" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Image ID="imgExitoDos" runat="server" ImageUrl="~/Imagenes/exito.png" Height="20px" Visible="false" />
                    <asp:Label ID="lblExitoDos" runat="server" CssClass="exitoPersonalizado" Width="100%" Visible="false" />
                </td>
            </tr>
        </table>
  
        <div style="text-align:center; padding: 20px;">
    <asp:Button ID="Button1" runat="server" Text="📄 Descargar PDF" CssClass="BotonModerno" OnClick="btnDescargarPDF_Click" Visible="false" />
    <asp:Button ID="btnSubirPDF" runat="server" Text="⬆️ Subir PDF" CssClass="BotonModernoSecundario" Visible="false" OnClick="btnSubirPDF_Click" />
    <asp:Button ID="btnReemplazarPDF" runat="server" Text="🔄 Reemplazar PDF" CssClass="BotonModernoSecundario" Visible="false" OnClick="btnReemplazarPDF_Click" />
</div>

<%-- Panel subir PDF (existente) --%>
<div style="text-align:center; padding: 20px;" runat="server" id="divUploadControls" visible="false" class="DivUploadElegante">
    <asp:FileUpload ID="fuPDF" runat="server" CssClass="FileUploadElegante" 
        onchange="mostrarOpcionesPosicion(this)" />
    <br />
    <div id="divPosicion" style="display:none; margin: 10px; padding: 10px; background:#f0f0f0; border-radius:5px;">
        <strong>¿Dónde desea insertar el PDF?</strong><br />
        <asp:RadioButtonList ID="rblPosicion" runat="server" RepeatDirection="Horizontal">
            <asp:ListItem Value="primero" Text="⬆️ Insertar al inicio" Selected="True" />
            <asp:ListItem Value="ultimo" Text="⬇️ Insertar al final" />
        </asp:RadioButtonList>
        <br />
        <asp:Button ID="btnConfirmarSubida" runat="server" Text="✅ Confirmar Subida"
            CssClass="BotonModerno" OnClick="btnConfirmarSubida_Click"
            ClientIDMode="Static" style="display:none;" />
    </div>
</div>

<%-- Panel reemplazar PDF (nuevo) --%>
<div style="text-align:center; padding: 20px;" runat="server" id="divReplaceControls" visible="false" class="DivUploadElegante">
    <p style="color:#c0392b; font-weight:bold;"> Esta acción eliminará el PDF actual y lo reemplazará completamente con el nuevo archivo.</p>
    <asp:FileUpload ID="fuPDFReemplazar" runat="server" CssClass="FileUploadElegante"
        onchange="mostrarBotonReemplazo(this)" />
    <br /><br />
    <asp:Button ID="btnConfirmarReemplazo" runat="server" Text=" Confirmar Reemplazo"
        CssClass="BotonModerno" OnClick="btnConfirmarReemplazo_Click"
        ClientIDMode="Static" style="display:none;" />
    &nbsp;
    <asp:Button ID="btnCancelarReemplazo" runat="server" Text="Cancelar"
        CssClass="BotonModernoSecundario" OnClick="btnCancelarReemplazo_Click" />
</div>

<script>
    function mostrarOpcionesPosicion(input) {
        if (input.files && input.files.length > 0) {
            document.getElementById('divPosicion').style.display = 'block';
            document.getElementById('btnConfirmarSubida').style.display = 'inline-block';
        } else {
            document.getElementById('divPosicion').style.display = 'none';
            document.getElementById('btnConfirmarSubida').style.display = 'none';
        }
    }

    function mostrarBotonReemplazo(input) {
        var btn = document.getElementById('btnConfirmarReemplazo');
        if (input.files && input.files.length > 0) {
            btn.style.display = 'inline-block';
        } else {
            btn.style.display = 'none';
        }
    }
</script>
        <!-- Modal de confirmación para trámite "devuelta" -->
<div id="modalConfirmDevolucion" class="modal-overlay" style="display:none;">
    <div class="modal-box">
        <h3>Confirmar actualización</h3>
        <p>¿Está seguro que desea actualizar la devolucion de esta incapacidad?</p>
        <div class="modal-botones">
            <button type="button" id="btnModalConfirmar" class="BotonModerno">Sí, confirmar</button>
            <button type="button" id="btnModalCancelar" class="BotonModernoSecundario">Cancelar</button>
        </div>
    </div>
</div>
<!-- Modal de selección de causal para "Pendiente" -->
<div id="modalConfirmPendiente" class="modal-overlay" style="display:none;">
    <div class="modal-box">
        <h3>Seleccione la causal</h3>
        <p>Indique por qué no fue posible radicar esta incapacidad ante la EPS:</p>
        <asp:DropDownList ID="ddlCausalPendiente" runat="server" CssClass="textBoxIngresoDatos" 
            ClientIDMode="Static" style="width:100%; margin-bottom:15px;" />
        <div class="modal-botones">
            <button type="button" id="btnModalAceptarPendiente" class="BotonModerno">Aceptar</button>
            <button type="button" id="btnModalCancelarPendiente" class="BotonModernoSecundario">Cancelar</button>
        </div>
        <!-- Botón real, oculto, que dispara la lógica de servidor -->
        <asp:Button ID="btnConfirmarPendiente" runat="server" Text="Aceptar" ClientIDMode="Static"
            style="display:none;" OnClick="btnConfirmarPendiente_Click" />
    </div>
</div>
        <script type="text/javascript">
            function mostrarModalPendiente() {
                document.getElementById('modalConfirmPendiente').style.display = 'flex';
                return false; // detiene el postback del botón original
            }

            document.addEventListener('DOMContentLoaded', function () {
                var btnAceptarPend = document.getElementById('btnModalAceptarPendiente');
                var btnCancelarPend = document.getElementById('btnModalCancelarPendiente');
                var modalPend = document.getElementById('modalConfirmPendiente');
                var btnConfirmarPendienteReal = document.getElementById('btnConfirmarPendiente');
                var ddlCausalPendiente = document.getElementById('ddlCausalPendiente');

                if (btnAceptarPend) {
                    btnAceptarPend.addEventListener('click', function () {
                        if (!ddlCausalPendiente || ddlCausalPendiente.value === '') {
                            alert('Debe seleccionar una causal.');
                            return;
                        }
                        modalPend.style.display = 'none';
                        btnConfirmarPendienteReal.click();
                    });
                }
                if (btnCancelarPend) {
                    btnCancelarPend.addEventListener('click', function () {
                        modalPend.style.display = 'none';
                    });
                }
            });
        </script>
<style>
    .modal-overlay {
        position: fixed;
        top: 0; left: 0; right: 0; bottom: 0;
        background: rgba(0,0,0,0.5);
        display: flex;
        align-items: center;
        justify-content: center;
        z-index: 9999;
    }
    .modal-box {
        background: #fff;
        padding: 25px 30px;
        border-radius: 8px;
        max-width: 400px;
        width: 90%;
        text-align: center;
        box-shadow: 0 4px 20px rgba(0,0,0,0.3);
    }
    .modal-botones {
        margin-top: 20px;
        display: flex;
        justify-content: center;
        gap: 15px;
    }
</style>

<script type="text/javascript">
    var confirmacionDevolucionAceptada = false;

    function mostrarModalConfirmacionDevolucion() {
        if (confirmacionDevolucionAceptada) {
            // Ya se confirmó, dejamos pasar el postback
            confirmacionDevolucionAceptada = false;
            return true;
        }
        document.getElementById('modalConfirmDevolucion').style.display = 'flex';
        return false; // detiene el postback hasta que se confirme
    }

    document.addEventListener('DOMContentLoaded', function () {
        var btnConfirmar = document.getElementById('btnModalConfirmar');
        var btnCancelar = document.getElementById('btnModalCancelar');
        var modal = document.getElementById('modalConfirmDevolucion');
        var btnRegistrar = document.getElementById("<%= btnRegistrar.ClientID %>");

        if (btnConfirmar) {
            btnConfirmar.addEventListener('click', function () {
                confirmacionDevolucionAceptada = true;
                modal.style.display = 'none';
                if (btnRegistrar) {
                    btnRegistrar.click();
                }
            });
        }

        if (btnCancelar) {
            btnCancelar.addEventListener('click', function () {
                modal.style.display = 'none';
            });
        }
    });
</script>
</asp:Content>
