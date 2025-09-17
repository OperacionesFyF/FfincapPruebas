<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargarPagos.aspx.vb" Inherits="Ffincap.CargarPagos" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <script type="text/javascript">
        function validarArchivo() {
            var fileUploader = document.getElementById("<%= FileUploader.ClientID %>");
            if (!fileUploader) return true; // seguridad

            var archivo = fileUploader.files[0];
            var valido = true;

            // Ocultar errores
            document.getElementById("errorArchIncor").style.display = "none";
            document.getElementById("errorArchFalta").style.display = "none";

            if (!archivo) {
                document.getElementById("errorArchFalta").style.display = "block";
                valido = false;
            } else {
                var extension = archivo.name.split('.').pop().toLowerCase();
                if (extension !== "xls" && extension !== "xlsx") {
                    document.getElementById("errorArchIncor").style.display = "block";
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
            <h2 class="titulo-form">ARCHIVO DE CARGA DE PAGOS</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>

              <tr>
                <td class="primeraColumna">
                            <asp:Label ID="Label1" runat="server" Text="EPS *" CssClass="fijoLabel"/>
                        </td>
                        <td>
                            <asp:DropDownList ID="ddlEPS" runat="server" CssClass="textBoxDatosIngreso" Width="98%"></asp:DropDownList>
                        </td>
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
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorArchIncor" runat="server" CssClass="mensajeError" ClientIDMode="Static"  Text="Solo permite archivos Excel (.xls o .xlsx)" style="display: none;" />
                    <asp:Label Id="errorArchFalta" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="El archivo excel es obligatorio" style="display: none;" />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblTotalLeidos" runat="server" Text="Total leidos:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalLeidos" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Cargados exitosamente:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaError" runat="server" Text="No cargados:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumPagCargaError" runat="server" Text="Pagos no cargados:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumPagCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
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
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false" Width="92%" />
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" Width="92%" />
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" Width="92%" />
                </td>
            </tr>
        </table>
    </div>
</asp:Content>
