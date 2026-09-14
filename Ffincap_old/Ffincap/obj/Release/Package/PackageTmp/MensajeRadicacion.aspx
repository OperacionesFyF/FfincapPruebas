<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="MensajeRadicacion.aspx.vb" Inherits="Ffincap.MensajeRadicacion" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
<meta http-equiv="Content-Type" content="text/html; charset=utf-8"/>
    <title></title>

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formExterno.css"/>

    <script type="text/javascript">
        document.addEventListener("DOMContentLoaded", function () {
            var modalOverlay = document.getElementById("modalOverlay");
            modalOverlay.style.display = "flex";
        });

        function imprimirPantalla() {
            window.print();

            return false;
        };
    </script>

</head>
<body>

    <form id="tblInicial" runat="server" >
        <div class="ventanaModal" id="modalOverlay">
            <div class="contenidoModal" id="modalContent">
                <asp:Image ID="imgLogo" CssClass="imgMensajeLogo" runat="server" ImageUrl="~/Imagenes/emp/emp_sanignacio.png" />
                    &nbsp;
                    <hr class="hrModal"/>
                    <br />
                    <div class="fondoTextoMensaje">
                        <asp:Label ID="lblMensaje" runat="server" CssClass="textModal"/>
                    </div>
                    <br />
                    <div id="divNota" class="fondoTextoMensaje" runat="server"> 
                        <asp:Label ID="lblNota" runat="server" CssClass="textModal"/>
                    </div>
                    <br />
                <asp:Button ID="btnGuardarPdf" runat="server" Text="Guardar" CssClass="botonEnviar" OnClientClick="imprimirPantalla();"/>
                <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="botonEnviar" />
            </div>
        </div>
    </form>

</body>
</html>
