<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CajaSincuadrar.aspx.vb" Inherits="Ffincap.CajaSincuadrar" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
<style>
    .contenedorCentro {
        display: flex;
        flex-direction: row;
        align-items: stretch;
        flex-wrap: wrap;
    }
    .cajaOpaca {
        width: 60% !important;
        max-width: 100% !important;
        box-sizing: border-box;
        flex: 0 0 60%;
    }
    @media (max-width: 900px) {
        .cajaOpaca,
        .cajaOpaca + .cajaOpaca {
            width: 100% !important;
            flex: 1 1 100%;
        }
    }
    .btnAccion {
        margin: 2px;
        padding: 4px 10px;
        cursor: pointer;
    }
</style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server" >
    <div class="contenedorCentro">
    <div class="cajaOpaca" >
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">Reporte sin soporte EPS</h2>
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
                        AutoPostBack="True" />
                </td>

              <td>
                    <asp:Label ID="lblValor" runat="server" Text="Valor *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtValor" AutoPostBack="True" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                    <asp:DropDownList ID="ddlValor" runat="server" CssClass="textBoxDatosIngreso" Width="100px" AutoPostBack="True" Visible="False" />
                </td>

                <td>
                    <asp:Label ID="lblRecibocaja" runat="server" Text="Recibo caja: *" CssClass="SeguFijoLabel" />
                  <asp:TextBox ID="txtRecibocaja" AutoPostBack="True" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                </td>
            </tr>
               <tr>
                   <td>&nbsp;</td>
               </tr>

               <tr>
                   <td colspan="2">
                       <asp:Button ID="btnGuardarCaja" runat="server" Text="Ingresar" CssClass="miBoton btnGuardarCaja" />
                   </td>
               <tr>
            <td>&nbsp;</td>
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
        <td>&nbsp;</td>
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

        </div>
     <table class="datagridListado" width="100%" >
     <tr>
         <td align="center">
             <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="9" CssClass="Grilla"
                 ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="5" Width="60%" AllowPaging="True"
                 OnPageIndexChanging="grdConfi_PageIndexChanging"
                 OnRowCommand="grdConfi_RowCommand">
                 <AlternatingRowStyle CssClass="alt" />
                 <Columns>
                     <asp:BoundField DataField="RECIBO_CAJA" HeaderText="RECIBO CAJA">
                         <HeaderStyle HorizontalAlign="Center" />
                         <ItemStyle HorizontalAlign="Center" />
                     </asp:BoundField>
                     <asp:BoundField DataField="NIT" HeaderText="NIT" DataFormatString="{0:n0}">
                         <HeaderStyle HorizontalAlign="Center" />
                         <ItemStyle HorizontalAlign="Center" />
                     </asp:BoundField>
                     <asp:BoundField DataField="NOMBRE_ENTIDAD" HeaderText="NOMBRE ENTIDAD">
                         <HeaderStyle HorizontalAlign="Center" />
                         <ItemStyle HorizontalAlign="Center" />
                     </asp:BoundField>
                     <asp:BoundField DataField="FECHA_PAGO" HeaderText="FECHA PAGO" DataFormatString="{0:dd/MM/yyyy}">
                         <HeaderStyle HorizontalAlign="Center" />
                         <ItemStyle HorizontalAlign="Center" />
                     </asp:BoundField>
                     <asp:BoundField DataField="VALOR_PAGADO" HeaderText="VALOR PAGADO" DataFormatString="{0:N2}">
                         <HeaderStyle HorizontalAlign="Center" />
                         <ItemStyle HorizontalAlign="Center" />
                     </asp:BoundField>

                     <asp:TemplateField HeaderText="Acciones">
                         <HeaderStyle HorizontalAlign="Center" />
                         <ItemStyle HorizontalAlign="Center" />
                         <ItemTemplate>
                             <asp:Button ID="btnEditar" runat="server"
                                 Text="Editar"
                                 CssClass="miBoton btnAccion"
                                 CommandName="Editar"
                                 CommandArgument='<%# Eval("RECIBO_CAJA") %>' />
                             <asp:Button ID="btnEliminar" runat="server"
                                 Text="Eliminar"
                                 CssClass="miBoton btnAccion"
                                 CommandName="Eliminar"
                                 CommandArgument='<%# Eval("RECIBO_CAJA") %>'
                                 OnClientClick="return confirm('¿Está seguro de eliminar este registro?');" />
                         </ItemTemplate>
                     </asp:TemplateField>
                 </Columns>
                 <FooterStyle CssClass="footer" />
                 <HeaderStyle HorizontalAlign="Center" />
                 <PagerStyle CssClass="pgr"/>
                 <RowStyle HorizontalAlign="Left" />
             </asp:GridView>

         </td>
     </tr>
     <tr>
         <td colspan="6">
             <asp:Image ID="imgErrorDos" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="25px" Visible="false" />
             <asp:Label ID="lblErrorDos" runat="server" CssClass="errorPersonalizado" Width="90%" Visible="false" />
         </td>
     </tr>
     <tr>
         <td colspan="6">
             <asp:Image ID="imgAdvertenciaDos" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" Height="20px" Visible="false" />
             <asp:Label ID="lblAdvertenciaDos" runat="server" CssClass="advertenciaPersonalizado" Width="90%" Visible="false" />
         </td>
     </tr>
     <tr>
         <td colspan="6">
             <asp:Image ID="imgExitoDos" runat="server" ImageUrl="~/Imagenes/exito.png" Height="20px" Visible="false" />
             <asp:Label ID="lblExitoDos" runat="server" CssClass="exitoPersonalizado" Width="90%" Visible="false" />
         </td>
     </tr>
 </table>
</asp:Content>