<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargaCastigada.aspx.vb" Inherits="Ffincap.CargaCastigada" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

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
                if (extension === "csv") {

                } else {
                    errorArchIncor.style.display = "block";
                    fileUploader.value = "";
                    valido = false;
                }
            }

            return valido;
        };

    </script>
        <script type="text/javascript">
            function mostrarCarga() {
                document.getElementById('<%= pnlLoading.ClientID %>').style.display = 'block';
            }
        </script>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <%-- ✅ Mensajes FUERA del panel --%>
    <table style="width:90%; margin-top:10px; margin-left:auto; margin-right:auto;">
        <tr>
            <td>
                <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false"/>
                <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false"/>
            </td>
        </tr>
        <tr>
            <td>
                <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
            </td>
        </tr>
        <tr>
            <td>
                <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
            </td>
        </tr>
    </table>

    <%-- ✅ Todo el contenido dentro del panel --%>
    <asp:Panel ID="pnlContenido" runat="server">
        <div class="cajaOpaca">
            <div class="fila-completa" id="titulo-caja">
                <h2 class="titulo-form">ARCHIVO DE CARGA DE CARGA CAMBIO CASTIGADA</h2>
            </div>
            <table id="tblExcepcion" runat="server" width="100%">
                <tr><td>&nbsp;</td></tr>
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
                        <asp:Label Id="errorArchIncor" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="Solo permite archivos Excel (.csv)" style="display: none;" />
                        <asp:Label Id="errorArchFalta" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="El archivo excel es obligatorio" style="display: none;" />
                    </td>
                </tr>
                <tr>
                    <td class="primeraColumna">
                        <asp:Label ID="lblTotalLeidas" runat="server" Text="Total leidas:" CssClass="fijoLabel" Visible="false" />
                    </td>
                    <td>
                        <asp:TextBox ID="txtTotalLeidas" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td class="primeraColumna">
                        <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Cargadas exitosamente:" CssClass="fijoLabel" Visible="false" />
                    </td>
                    <td>
                        <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td class="primeraColumna">
                        <asp:Label ID="lblNumCargaError" runat="server" Text="No cargadas:" CssClass="fijoLabel" Visible="false" />
                    </td>
                    <td>
                        <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td class="primeraColumna">
                        <asp:Label ID="lblNumRadCargaError" runat="server" Text="Número Radicado no cargadas:" CssClass="fijoLabel" Visible="false" />
                    </td>
                    <td>
                        <asp:TextBox ID="txtNumRadCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td colspan="2" style="text-align:center;">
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
            </table>
        </div>

        <asp:Panel ID="pnlLoading" runat="server" CssClass="loadingPanel" Style="display:none;">
            <div class="loadingOverlay">
                <div class="spinner"></div>
                <p>Cargando, por favor espere...</p>
            </div>
        </asp:Panel>

    </asp:Panel>

</asp:Content>

