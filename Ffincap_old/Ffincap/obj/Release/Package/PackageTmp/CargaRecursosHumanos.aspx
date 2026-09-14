<%@ Page Language="vb"   Async="true"  AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargaRecursosHumanos.aspx.vb" Inherits="Ffincap.CargaRecursosHumanos" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
   <script type="text/javascript">
       function validarArchivo() {
           var fileUploader = document.getElementById("<%= FileUploader.ClientID %>");
        var archivo = fileUploader.files[0];
        var valido = true;
       var fechaInicio = document.getElementById("<%= txtFechaInicio.ClientID %>").value.trim();
        var fechaFin = document.getElementById("<%= txtFechaFin.ClientID %>").value.trim();
           errorArchIncor.style.display = "none";
           errorArchFalta.style.display = "none";
           if (fechaInicio === "" || fechaFin === "") {
               alert("Debe ingresar ambas fechas antes de adjuntar un archivo.");
               fileUploader.value = "";
               return false;
           }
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
   </script>
    <script type="text/javascript">
        function verificarFechasYActivarUploader() {
            var fechaInicio = document.getElementById("<%= txtFechaInicio.ClientID %>").value.trim();
        var fechaFin = document.getElementById("<%= txtFechaFin.ClientID %>").value.trim();
        var uploader = document.getElementById("<%= FileUploader.ClientID %>");

        if (fechaInicio !== "" && fechaFin !== "") {
            uploader.disabled = false;
        } else {
            uploader.disabled = true;
            uploader.value = "";
        }
    }
    window.onload = function () {
        verificarFechasYActivarUploader();
        document.getElementById("<%= txtFechaInicio.ClientID %>").addEventListener("input", verificarFechasYActivarUploader);
        document.getElementById("<%= txtFechaFin.ClientID %>").addEventListener("input", verificarFechasYActivarUploader);
        };
    </script>
     <style type="text/css">
         .loadingPanel {
    position: fixed;
    top: 0;
    left: 0;
    width: 100%;
    height: 100%;
    background-color: rgba(0,0,0,0.5);
    z-index: 10000;
}
.loadingOverlay {
    position: absolute;
    top: 50%;
    left: 50%;
    transform: translate(-50%, -50%);
    text-align: center;
    color: white;
}
.spinner {
    border: 8px solid #f3f3f3;
    border-top: 8px solid #3498db;
    border-radius: 50%;
    width: 60px;
    height: 60px;
    margin: auto;
    animation: spin 1s linear infinite;
}
@keyframes spin {
    0% { transform: rotate(0deg); }
    100% { transform: rotate(360deg); }
}
     </style>
    <script type="text/javascript">
        function mostrarCarga() {
            document.getElementById('<%= pnlLoading.ClientID %>').style.display = 'block';
        }
    </script>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
     <asp:Panel ID="pnlContenido" runat="server">

    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">ARCHIVO DE CARGA DE RECURSOS HUMANOS</h2>
        </div>
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr><td>&nbsp;</td></tr>
           <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblFechaInicio" runat="server" Text="Fecha inicial: *" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtFechaInicio" runat="server" CssClass="textBoxDatosIngreso" Width="98%" placeholder="dd/mm/aaaa"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblFechaFin" runat="server" Text="Fecha final: *" CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtFechaFin" runat="server" CssClass="textBoxDatosIngreso" Width="98%" placeholder="dd/mm/aaaa"/>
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
                <td class="primeraColumna"></td>
                <td>
                    <asp:Label Id="errorArchIncor" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="Solo permite archivos Excel (.csv)" style="display: none;" />
                    <asp:Label Id="errorArchFalta" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="El archivo excel es obligatorio" style="display: none;" />
                </td>
            </tr>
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
                   <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Cargados exitosamente:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaError" runat="server" Text="Error de datos:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumRadCargaError" runat="server" Text="Duplicados:" CssClass="fijoLabel" Visible="false" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumRadCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="98%" Enabled="false" Visible="false" />
                </td>
            </tr>
            <tr><td>&nbsp;</td></tr>
            <tr>
                <td colspan="2" style="text-align: center;">
                    <asp:Button ID="btnCargar" runat="server" Text="Cargar" CssClass="miBoton btnRegistrar"
                OnClick="btnCargar_Click"
                OnClientClick="if (validarArchivo()) { mostrarCarga(); return true; } else { return false; }" />

                </td>
            </tr>
               </table>
    </div>
              </asp:Panel>

         <div class="cajaOpaca"> 
         <table id="Table1"  runat="server" width="100%">
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnResultado" runat="server" Text="Resultado" CssClass="miBoton btnRegistrar" Visible="false"/>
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
          <tr>           
            <td colspan="2">
                    <div style="text-align: center;">
                        <asp:Button ID="btnDescargarExcel" runat="server" Text="Descargar Excel Recursos Humanos" CssClass="miBoton btnRegistrar" OnClick="btnDescargarExcel_Click" Visible="false" />
                    </div>
             </td>
        </tr>
        </table>
    </div>




    <asp:Panel ID="pnlLoading" runat="server" CssClass="loadingPanel" Style="display:none;">
    <div class="loadingOverlay">
        <div class="spinner"></div>
        <p>Cargando, por favor espere...</p>
    </div>
</asp:Panel>
</asp:Content>
