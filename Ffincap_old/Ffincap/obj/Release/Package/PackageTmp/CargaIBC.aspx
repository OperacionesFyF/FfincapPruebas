<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargaIBC.aspx.vb" Inherits="Ffincap.CargaIBC" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <style type="text/css">
        /* ... tus estilos se mantienen igual ... */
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
                // CAMBIO: Validar que sea Excel (xlsx o xls)
                if (extension !== "xlsx" && extension !== "xls") {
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
            <h2 class="titulo-form">ARCHIVO DE CARGA IBC (EXCEL)</h2>
        </div>

        <table id="tblExcepcion" runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>

            <%-- Archivo --%>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblAfp" runat="server" Text="Archivo Excel a cargar: *" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:FileUpload ID="FileUploader" runat="server" CssClass="textBoxDatosIngreso" Width="98%" onchange="validarArchivo()" accept=".xlsx, .xls" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna"></td>
                <td>
                    <asp:Label Id="errorArchIncor" runat="server" CssClass="mensajeError" ClientIDMode="Static"
                        Text="Solo permite archivos Excel (.xlsx, .xls)" style="display: none;" />
                    <asp:Label Id="errorArchFalta" runat="server" CssClass="mensajeError" ClientIDMode="Static"
                        Text="El archivo Excel es obligatorio" style="display: none;" />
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
                    <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Empleados actualizados:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumCargaError" runat="server" Text="Errores de lectura:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumNoCargados" runat="server" Text="Empleados no encontrados:" CssClass="fijoLabel" Visible="false" />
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
                        CssClass="miBoton btnRegistrar" Visible="false" OnClick="btnDescargarNoCargados_Click" />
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