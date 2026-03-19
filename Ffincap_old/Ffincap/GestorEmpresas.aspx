<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="GestorEmpresas.aspx.vb" Inherits="Ffincap.GestorEmpresas" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <style type="text/css">
        #ContentPlaceHolder2 .bloque-form {
            display: block;
            margin-bottom: 20px;
        }       
        #ContentPlaceHolder2 .bloque-form td {
            display: inline-block;
            vertical-align: top;
            min-width: 250px;
            padding: 12px;
        }        
        #ContentPlaceHolder2 .SeguFijoLabel {
            display: block;
            margin-bottom: 6px;
            color: #333;
        }       
        #ContentPlaceHolder2 .textBoxDatosIngreso {
            width: 100% !important;
            box-sizing: border-box;
            padding: 6px 8px;
        }   
        #ContentPlaceHolder2 .titulo-form {
            font-size: 16px;
            padding: 15px;
        }    
        @media (max-width: 1024px) {
            #ContentPlaceHolder2 .bloque-form td {
                display: block;
                width: 100%;
                min-width: auto;
            }
        }
    </style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">CARGA DE PAGOS DESDE AZURE STORAGE</h2>
        </div>
        <table class="bloque-form" width="100%">
             <tr>
                 <td width="180px">
                     <asp:Label ID="lblEMPRESA" runat="server" Text="EMPRESA: *" CssClass="SeguFijoLabel" />
                 </td>
                 <td>
                     <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso" Width="350px" />
                 </td>
             </tr>
        </table>
        
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorArchIncor" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="Solo permite archivos Excel (.csv)" style="display: none;" />
                    <asp:Label Id="errorArchFalta" runat="server" CssClass="mensajeError" ClientIDMode="Static" Text="El archivo excel es obligatorio" style="display: none;" />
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