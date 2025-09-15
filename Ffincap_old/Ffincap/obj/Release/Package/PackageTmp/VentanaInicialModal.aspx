<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="VentanaInicialModal.aspx.vb" Inherits="Ffincap.VentanaInicialModal" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
 
    <script type="text/javascript">
        document.addEventListener("DOMContentLoaded", function () {
            var modalOverlay = document.getElementById("modalOverlay");
            var modalContent = document.getElementById("modalContent");
            var btnSeleccionarModal = document.getElementById("btnSeleccionar");

            modalOverlay.style.display = "flex";

            btnSeleccionarModal.addEventListener("click", function () {
                modalOverlay.style.display = "none";
            });

            function btnSeleccionar() {
                if (event.target === btnSeleccionarModal) {
                    modalOverlay.style.display = "none";
                }
            }

            modalContent.addEventListener("click", btnSeleccionar);
        });
    </script>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    
    <table ID="tblInicial" runat="server" width="100%" >
        <tr>
            <td>
                &nbsp;  
                <div class="ventanaModal" id="modalOverlay">
                    <div class="contenidoModal" id="modalContent">
                        <asp:Label ID="lblTitulo" runat="server" Text="SELECCIONAR EMPRESA" CssClass="tituloModal"/>
                        &nbsp;
                        <hr class="hrModal"/>
                        <br />
                        <asp:DropDownList class="seleccion" ID="ddlEmpresa" runat="server" CssClass="textBoxIngresoDatos" />
                        &nbsp;
                        <hr/><br />
                        <asp:Button ID="btnSeleccionar" runat="server" Text="Ingresar" CssClass="miBoton btnRegistrar" />
                        <br />                                 
                        <asp:Label ID="lblMensaje" runat="server" ForeColor="Red" CssClass="mensajeError" />

                    </div>
                </div>
            </td>            
        </tr>
    </table>

</asp:Content>
