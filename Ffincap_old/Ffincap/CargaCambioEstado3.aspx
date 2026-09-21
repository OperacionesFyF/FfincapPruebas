<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargaCambioEstado3.aspx.vb" Inherits="Ffincap.CargaCambioEstado3" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <style type="text/css">
        .loadingPanel {
            position: fixed; top: 0; left: 0;
            width: 100%; height: 100%;
            background-color: rgba(0,0,0,0.5);
            z-index: 10000;
        }
        .loadingOverlay {
            position: absolute; top: 50%; left: 50%;
            transform: translate(-50%, -50%);
            text-align: center; color: white;
        }
        .spinner {
            border: 8px solid #f3f3f3;
            border-top: 8px solid #3498db;
            border-radius: 50%;
            width: 60px; height: 60px;
            margin: auto;
            animation: spin 1s linear infinite;
        }
        @keyframes spin {
            0%   { transform: rotate(0deg); }
            100% { transform: rotate(360deg); }
        }
        .gridNoCargados {
            width: 98%;
            border-collapse: collapse;
            margin-top: 8px;
            font-size: 12px;
        }
        .gridNoCargados th {
            background-color: #f0f0f0;
            border: 1px solid #ccc;
            padding: 6px;
            text-align: left;
        }
        .gridNoCargados td {
            border: 1px solid #ccc;
            padding: 6px;
        }
    </style>

    <script type="text/javascript">
        function validarArchivo() {
            var fileUploader = document.getElementById("<%= FileUploader.ClientID %>");
            var archivo = fileUploader.files[0];
            var valido = true;

            errorArchIncor.style.display = "none";
            errorArchFalta.style.display = "none";

            if (fileUploader.files.length <= 0) {
                errorArchFalta.style.display = "block";
                valido = false;
            } else {
                var extension = archivo.name.split('.').pop().toLowerCase();
                if (extension !== "csv") {
                    errorArchIncor.style.display = "block";
                    fileUploader.value = "";
                    valido = false;
                }
            }
            return valido;
        }

        function mostrarCarga() {
            document.getElementById('<%= pnlLoading.ClientID %>').style.display = 'block';
        }
    </script>

</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">ARCHIVO DE CARGA DE DEVUELTAS</h2>
        </div>

        <table id="tblExcepcion" runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>

            <%-- Archivo --%>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblAfp" runat="server" Text="Archivo a cargar: *" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:FileUpload ID="FileUploader" runat="server" CssClass="textBoxDatosIngreso" Width="98%" onchange="validarArchivo()" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna"></td>
                <td>
                    <asp:Label Id="errorArchIncor" runat="server" CssClass="mensajeError" ClientIDMode="Static"
                        Text="Solo permite archivos Excel (.csv)" style="display: none;" />
                    <asp:Label Id="errorArchFalta" runat="server" CssClass="mensajeError" ClientIDMode="Static"
                        Text="El archivo excel es obligatorio" style="display: none;" />
                </td>
            </tr>

            <tr><td>&nbsp;</td></tr>

            <%-- Resumen resultados --%>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblTotalLeidas" runat="server" Text="Total leídos:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalLeidas" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Actualizados exitosamente:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumCargaError" runat="server" Text="No actualizados:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumNoCargados" runat="server" Text="No cargados (estado distinto a 2, 12, 3):" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumNoCargados" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>

            <%-- Detalle de no cargados --%>
            <tr>
                <td colspan="2">
                    <asp:Label ID="lblDetalleNoCargados" runat="server" Text="Detalle de registros NO cargados:" CssClass="fijoLabel" Visible="false" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:GridView ID="gvNoCargados" runat="server" AutoGenerateColumns="false" Visible="false"
                        CssClass="gridNoCargados" GridLines="Both">
                        <Columns>
                            <asp:BoundField DataField="NUMRAD" HeaderText="NUMRAD" />
                            <asp:BoundField DataField="NO_RADICACION" HeaderText="NO_RADICACION" />
                            <asp:BoundField DataField="NIT" HeaderText="NIT" />
                            <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="NUMERO_IDENTIFICACION" />
                            <asp:BoundField DataField="Motivo" HeaderText="Motivo" />
                        </Columns>
                    </asp:GridView>
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnDescargarNoCargados" runat="server" Text="Descargar NO cargados (CSV)"
                        CssClass="miBoton btnRegistrar" Visible="false" />
                </td>
            </tr>

            <tr><td>&nbsp;</td></tr>

            <%-- Botón --%>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnCargar" runat="server" Text="Cargar" CssClass="miBoton btnRegistrar"
                        OnClientClick="if (validarArchivo()) { mostrarCarga(); return true; } else { return false; }" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnResultado" runat="server" Text="Resultado" CssClass="miBoton btnRegistrar" Visible="false"/>
                </td>
            </tr>

            <tr><td>&nbsp;</td></tr>

            <%-- Mensajes --%>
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

    <%-- Spinner de carga --%>
    <asp:Panel ID="pnlLoading" runat="server" CssClass="loadingPanel" Style="display:none;">
        <div class="loadingOverlay">
            <div class="spinner"></div>
            <p>Cargando, por favor espere...</p>
        </div>
    </asp:Panel>

</asp:Content>