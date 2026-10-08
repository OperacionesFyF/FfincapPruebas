<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargarIncapacidad.aspx.vb" Inherits="Ffincap.CargarIncapacidad" %>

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
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">ARCHIVO DE CARGA DE INCAPACIDADES</h2>
        </div>

        <table id="tblExcepcion" runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>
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
                    <asp:Label ID="lblTotalLeidas" runat="server" Text="Total leidos:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalLeidas" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Cargados exitosamente:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumNoOk" runat="server" Text="No OK:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumNoOk" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumCargaError" runat="server" Text="No cargados:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>

            <!-- ── Aquí va el detalle de los rechazados ── -->
            <tr id="filaNoCargados" runat="server">
                <td colspan="2">
                    <asp:Label ID="lblNumRadCargaError" runat="server"
                        Text="Detalle de incapacidades no cargadas:"
                        CssClass="fijoLabel" Visible="false" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:GridView ID="gvNoCargados" runat="server"
                        AutoGenerateColumns="false"
                        CssClass="gridView"
                        Width="98%"
                        Visible="false"
                        EmptyDataText="No hay registros rechazados."
                        GridLines="Both"
                        CellPadding="4">
                        <HeaderStyle BackColor="#003366" ForeColor="White" Font-Bold="true" />
                        <RowStyle BackColor="#F2F2F2" />
                        <AlternatingRowStyle BackColor="#FFFFFF" />
                        <Columns>
                            <asp:BoundField DataField="NO_RADICACION" HeaderText="No. Radicación" ItemStyle-Width="30%" />
                            <asp:BoundField DataField="ESTADO_CARGA" HeaderText="Motivo del rechazo" ItemStyle-Width="70%" />
                        </Columns>
                    </asp:GridView>
                </td>
            </tr>

            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnCargar" runat="server" Text="Cargar" CssClass="miBoton btnRegistrar" OnClientClick="return validarArchivo();" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnResultado" runat="server" Text="Resultado" CssClass="miBoton btnRegistrar" Visible="false"/>
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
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