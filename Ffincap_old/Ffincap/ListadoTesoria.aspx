<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoTesoria.aspx.vb" Inherits="Ffincap.ListadoTesoria" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

<style type="text/css">
    #ContentPlaceHolder2 {
        display: flex;
        flex-wrap: wrap;
        gap: 20px;
        align-items: flex-start;
    }
    
    #ContentPlaceHolder2 .cajaOpaca {
        flex: 1;
        min-width: 45%;
        box-sizing: border-box;
    }
    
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
        font-weight: bold;
    }
    
    #ContentPlaceHolder2 .textBoxDatosIngreso {
        width: 100% !important;
        box-sizing: border-box;
        padding: 6px 8px;
    }
    
    #ContentPlaceHolder2 .titulo-form {
        font-size: 18px;
        padding: 15px;
        font-weight: bold;
    }
    
    #ContentPlaceHolder2 .fijoLabel {
        font-weight: bold;
        color: #333;
    }
    
    #ContentPlaceHolder2 .primeraColumna {
        width: 200px;
        text-align: right;
        padding-right: 15px;
        vertical-align: middle;
    }
    
    @media (max-width: 1024px) {
        #ContentPlaceHolder2 {
            flex-direction: column;
        }
        
        #ContentPlaceHolder2 .cajaOpaca {
            width: 100%;
            min-width: 100%;
        }
        
        #ContentPlaceHolder2 .bloque-form td {
            display: block;
            width: 100%;
            min-width: auto;
        }
        
        #ContentPlaceHolder2 .primeraColumna {
            width: 100%;
            text-align: left;
            padding-right: 0;
        }
    }
</style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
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
                    <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                   <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                </td>

                <td>
                    <asp:Label ID="lblFechaPago" runat="server" Text="Fecha Pago: *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtFechaPago" runat="server" type="date"
                        CssClass="textBoxDatosIngreso" Width="100px" onchange="generarReciboCaja()" />
                </td>

                <td>
                    <asp:Label ID="lblValor" runat="server" Text="Valor Pagado: *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtValor" runat="server"
                        CssClass="textBoxDatosIngreso" Width="100px" />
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
        <table id="tblExcepcion2" runat="server" width="100%">
       
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblTotalLeidos" runat="server" Text="Total leidos:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalLeidos" runat="server" CssClass="textBoxDatosIngreso" Width="15%" Enabled="false" />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Cargados exitosamente:" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="15%" Enabled="false"  />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaError" runat="server" Text="No cargados:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="15%" Enabled="false"  />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumPagCargaError" runat="server" Text="Pagos no cargados:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtNumPagCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="15%" Enabled="false"  />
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
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado"  Width="15%" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" />
                </td>
                <td>
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado"  Width="15%" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg"  />
                </td>
                <td>
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado"  Width="92%" />
                </td>
            </tr>
        </table>
    </div>
</asp:Content>