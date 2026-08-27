<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargarPagos.aspx.vb" Inherits="Ffincap.CargarPagos" %>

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
                    <asp:Label ID="lblMes" runat="server" Text="Mes: *" CssClass="SeguFijoLabel" />
                </td>
                <td>
                    <asp:DropDownList ID="ddlMES" runat="server" CssClass="textBoxDatosIngreso" Width="350px" />
                </td>
            </tr>
            
            <tr>
                <td width="180px">
                    <asp:Label ID="lblEPS" runat="server" Text="EPS: *" CssClass="SeguFijoLabel" />
                </td>
                <td>
                    <asp:DropDownList ID="ddlEPS" runat="server" CssClass="textBoxDatosIngreso" Width="350px" />
                </td>
            </tr>
             <tr>
                 <td width="180px">
                     <asp:Label ID="lblARL" runat="server" Text="ARL: *" CssClass="SeguFijoLabel" />
                 </td>
                 <td>
                     <asp:DropDownList ID="ddlARL" runat="server" CssClass="textBoxDatosIngreso" Width="350px" />
                 </td>
             </tr>
        </table>
        <table id="tblExcepcion2" runat="server" width="100%">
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
                    <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Pagos en estado OK:" CssClass="fijoLabel" Visible="false" />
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
                    <td class="primeraColumna" style="vertical-align: top; padding-top: 10px;">
                        <asp:Label ID="lblNumPagCargaError" runat="server" Text="Pagos no cargados:" CssClass="fijoLabel" Visible="false" />
                    </td>
                    <td>
                        <asp:TextBox ID="txtNumPagCargaError" runat="server" 
                            CssClass="textBoxDatosIngreso" 
                            Width="92%" 
                            TextMode="MultiLine" 
                            Rows="6" 
                            Enabled="false" 
                            Visible="false"
                            style="resize: vertical; min-height: 100px; white-space: pre-wrap; overflow-y: auto;" />
                    </td>
            </tr>
            <tr>
    <td class="primeraColumna">
        <asp:Label ID="lblValorTotalPagado" runat="server" Text="Valor total pagado:" CssClass="fijoLabel" Visible="false" />
    </td>
    <td>
        <asp:TextBox ID="txtValorTotalPagado" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
    </td>
</tr>

<tr>
    <td class="primeraColumna">
        <asp:Label ID="lblRegistrosConsolidados" runat="server" Text="Registros consolidados:" CssClass="fijoLabel" Visible="false" />
    </td>
    <td>
        <asp:TextBox ID="txtRegistrosConsolidados" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
    </td>
</tr>
<%-- REEMPLAZA el <tr> de lblDetalleConsolidados y los controles sueltos por esto: --%>

<tr>
    <td class="primeraColumna">
        <asp:Label ID="lblTotalArchivos" runat="server" Text="Total archivos encontrados:" CssClass="fijoLabel" Visible="false" />
    </td>
    <td>
        <asp:TextBox ID="txtTotalArchivos" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
    </td>
</tr>

<tr>
    <td class="primeraColumna">
        <asp:Label ID="lblArchivosExitosos" runat="server" Text="Archivos procesados exitosamente:" CssClass="fijoLabel" Visible="false" />
    </td>
    <td>
        <asp:TextBox ID="txtArchivosExitosos" runat="server" CssClass="textBoxDatosIngreso" Width="92%" Enabled="false" Visible="false" />
    </td>
</tr>

<tr>
    <td class="primeraColumna" style="vertical-align: top; padding-top: 10px;">
        <asp:Label ID="lblDetalleConsolidados" runat="server" Text="Detalle consolidados:" CssClass="fijoLabel" Visible="false" />
    </td>
    <td>
        <asp:TextBox ID="txtDetalleConsolidados" runat="server" 
            CssClass="textBoxDatosIngreso" 
            Width="92%" 
            TextMode="MultiLine" 
            Rows="4" 
            Enabled="false" 
            Visible="false"
            style="resize: vertical; min-height: 80px; white-space: pre-wrap; overflow-y: auto;" />
    </td>
</tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnCargar" runat="server" Text="Cargar desde Azure" CssClass="miBoton btnRegistrar" />
                </td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnResultado" runat="server" Text="Ver Resultado" CssClass="miBoton btnRegistrar" Visible="false"/>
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