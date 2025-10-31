<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CierreContable.aspx.vb" Inherits="Ffincap.CierreContable" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div style="display: flex; justify-content: center; align-items: center; padding-top: 40px;">
        <div class="cajaOpaca" style="max-width: 700px; width: 100%;">

            <div style="text-align: center; margin-bottom: 20px;">
                <h2 class="titulo-form">CIERRE CONTABLE</h2>
            </div>

            <asp:ScriptManager ID="ScriptManager1" runat="server" EnableScriptGlobalization="True" />

            <table id="tblExcepcion" runat="server" style="margin: 0 auto; width: 100%;">
                <tr>
                    <td colspan="2">
                        <asp:Label ID="lblFecha" runat="server" Text="FECHA CIERRE:" CssClass="fijoLabel" />
                        <asp:TextBox ID="txtFechaInicial" runat="server" CssClass="textBoxDatosIngreso" />
                        <asp:CalendarExtender ID="calFechaInicial" TargetControlID="txtFechaInicial" Format="yyyy-MM-dd" runat="server" />                   
                    </td>
                </tr>

                <tr>
                    <td colspan="2" style="text-align: center; padding-top: 15px;">
                        <asp:Button ID="btnBuscar" runat="server" Text="CONTABILIZAR" CssClass="miBoton btnRegistrar" />
                    </td>
                </tr>

                <tr><td colspan="2">&nbsp;</td></tr>

                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
                    </td>
                </tr>
                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
                    </td>
                </tr>
            </table>
        </div>
    </div>

    <asp:Panel ID="pnlFechas" runat="server" CssClass="modal" Style="display:none;">
        <div class="modal-content">
            <h3>Configuración de Fechas de Cierre Contable</h3>
            <table class="tabla-fechas">
                <tr>
                    <th>Concepto</th>
                    <th>Fecha Inicio</th>
                    <th>Fecha Fin</th>
                    <th>Fecha Cierre</th>
                </tr>
                <tr>
                    <td>CXC</td>
                    <td><asp:TextBox ID="txtInicioCXC" runat="server" CssClass="form-control" /></td>
                    <td><asp:TextBox ID="txtFinCXC" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                    <td><asp:TextBox ID="txtCierreCXC" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                </tr>
                <tr>
                    <td>Pagadas</td>
                    <td><asp:TextBox ID="txtInicioPagadas" runat="server" CssClass="form-control" /></td>
                    <td><asp:TextBox ID="txtFinPagadas" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                    <td><asp:TextBox ID="txtCierrePagadas" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                </tr>
                <tr>
                    <td>Doble Pago</td>
                    <td><asp:TextBox ID="txtInicioDP" runat="server" CssClass="form-control" /></td>
                    <td><asp:TextBox ID="txtFinDP" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                    <td><asp:TextBox ID="txtCierreDP" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                </tr>
                <tr>
                    <td>Anticipos</td>
                    <td><asp:TextBox ID="txtInicioAnticipo" runat="server" CssClass="form-control" /></td>
                    <td><asp:TextBox ID="txtFinAnticipo" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                    <td><asp:TextBox ID="txtCierreAnticipo" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                </tr>
            </table>

            <div class="modal-buttons">
                <asp:Button ID="btnAceptarFechas" runat="server" Text="Aceptar" CssClass="btn btn-primary" />
                <asp:Button ID="btnCancelarFechas" runat="server" Text="Cancelar" CssClass="btn btn-secondary" />
            </div>
        </div>
    </asp:Panel>

    <!-- Fondo del modal -->
    <div id="modalBackground" class="modal-background" style="display:none;"></div>

    <script>
        function mostrarModalFechas() {
            document.getElementById('<%= pnlFechas.ClientID %>').style.display = 'block';
            document.getElementById('modalBackground').style.display = 'block';
        }
        function ocultarModalFechas() {
            document.getElementById('<%= pnlFechas.ClientID %>').style.display = 'none';
            document.getElementById('modalBackground').style.display = 'none';
        }
    </script>

</asp:Content>
