<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoTesoria.aspx.vb" Inherits="Ffincap.ListadoTesoria" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server" >
    <div class="contenedorCentro">
    <div class="cajaOpaca" >
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">REPORTE INGRESOS</h2>
        </div>
  
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>
        </table>
        <table class="bloque-form" width="100%">
            <tr>
               <td>
                    <asp:Label ID="lblEPS" runat="server" Text="Eps: *" CssClass="SeguFijoLabel" />
                   <asp:DropDownList ID="ddlEPS" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                </td>
                <td>
                     <asp:Label ID="lblArl" runat="server" Text="Arl: *" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlARL" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                 </td>
                <td>
                    <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                   <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                </td>

                <td>
                    <asp:Label ID="lblFechaPago" runat="server" Text="Fecha Pago: *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtFechaPago" runat="server" type="date"
                        CssClass="textBoxDatosIngreso" Width="100px" 
                        AutoPostBack="True" OnTextChanged="txtFechaPago_TextChanged" />
                </td>

              <td>
                    <asp:Label ID="lblValor" runat="server" Text="Valor *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtValor" AutoPostBack="True" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                    <asp:DropDownList ID="ddlValor" runat="server" CssClass="textBoxDatosIngreso" Width="100px" AutoPostBack="True" Visible="False" />
                </td>

                <td>
                    <asp:Label ID="lblRecibocaja" runat="server" Text="Recibo caja: *" CssClass="SeguFijoLabel" />
                     <asp:DropDownList ID="ddlRecibocaja" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                </td>
            </tr>
               <tr>
                   <td>&nbsp;</td>
               </tr>

               <tr>
                   <td colspan="2">
                       <asp:Button ID="btnGuardarCaja" runat="server" Text="Ingresar" CssClass="miBoton btnGuardarCaja" />
                   </td>
               </tr>
        </table>
    </div>
    
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja2">
            <h2 class="titulo-form">RESULTADOS INGRESO</h2>
        </div>
        
        <table id="bloque_form" runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblTotalLeidos" runat="server" Text="Recibo de Caja:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalLeidos" runat="server" CssClass="textBoxDatosIngreso" Width="30%" Enabled="false" />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Valor en TESORERÍA:" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="30%" Enabled="false"  />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaError" runat="server" Text="Valor en HISPAGOS:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="30%" Enabled="false"  />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumPagCargaError" runat="server" Text="Diferencia:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtNumPagCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="30%" Enabled="false"  />
                </td>
            </tr>

            <tr>
                <td>&nbsp;</td>
            </tr>

            <tr>
                <td>&nbsp;</td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" />
                </td>
                <td>
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado"  Width="90%" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" />
                </td>
                <td>
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado"  Width="90%" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg"  />
                </td>
                <td>
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado"  Width="90%" />
                </td>
            </tr>
        </table>
    </div>
        </div>
</asp:Content>