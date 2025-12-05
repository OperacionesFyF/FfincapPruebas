<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CierreContable.aspx.vb" Inherits="Ffincap.CierreContable" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
 
<style type="text/css">
   /* Fuerza el calendario a estar siempre arriba de cualquier modal */
.ajax__calendar_container {
    position: absolute !important;
    z-index: 200000 !important; /* Bien por encima del modal */
}

.ajax__calendar {
    z-index: 200001 !important;
}

.ajax__calendar_container table {
    background-color: white !important;
    border: 1px solid #ccc !important;
    box-shadow: 0 4px 12px rgba(0,0,0,0.35) !important;
}

.modal {
    position: fixed !important;
    z-index: 10000 !important;
    top: 0 !important;
    left: 0 !important;
    width: 100% !important;
    height: 100% !important;
    background: rgba(0,0,0,0.6) !important;
    padding: 20px !important;
    overflow: visible !important;

}

.modal-content {
    position: relative !important;
    background-color: #ffffff !important;
    margin: 5% auto !important;
    padding: 25px !important;
    border: 2px solid #888 !important;
    border-radius: 8px !important;
    width: 90% !important;
    max-width: 700px !important;
    box-shadow: 0 4px 8px rgba(0,0,0,0.2) !important;
    z-index: 10002 !important;
}

.modal-content h3 {
    text-align: center !important;
    color: #00467f !important;
    margin-bottom: 20px !important;
    margin-top: 0 !important;
    font-size: 18px !important;
    font-weight: bold !important;
}

.tabla-fechas {
    width: 100% !important;
    border-collapse: collapse !important;
    margin-bottom: 15px !important;
}

.tabla-fechas th, 
.tabla-fechas td {
    border: 1px solid #ccc !important;
    padding: 8px !important;
    text-align: center !important;
    font-size: 12px !important;
}

.tabla-fechas th {
    background-color: #f0f0f0 !important;
    font-weight: bold !important;
    color: #333 !important;
}

.tabla-fechas .form-control {
    width: 95% !important;
    padding: 5px !important;
    border: 1px solid #ccc !important;
    border-radius: 3px !important;
    font-size: 11px !important;
}

.modal-buttons {
    text-align: center !important;
    margin-top: 20px !important;
}

.modal-buttons .btn {
    margin: 0 10px !important;
    padding: 8px 20px !important;
    border: none !important;
    border-radius: 4px !important;
    cursor: pointer !important;
    font-size: 12px !important;
    font-weight: bold !important;
}

.modal-buttons .btn-primary {
    background-color: #3864FF !important;
    color: white !important;
}

.modal-buttons .btn-primary:hover {
    background-color: #2850dd !important;
}

.modal-buttons .btn-secondary {
    background-color: #6c757d !important;
    color: white !important;
}

.modal-buttons .btn-secondary:hover {
    background-color: #5a6268 !important;
}

.modal-background {
    display: none !important;
    position: fixed !important;
    top: 0 !important;
    left: 0 !important;
    width: 100% !important;
    height: 100% !important;
    background-color: rgba(0,0,0,0.5) !important;
    z-index: 9999 !important;
}
	</style>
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
<!-- Fondo del modal -->
    <div id="modalBackground" class="modal-background" style="display:none;"></div>

    <asp:Panel ID="pnlFechas" runat="server" CssClass="modal" Style="display:none; position:fixed; z-index:10001;">
        <div class="modal-content" style="position:relative; z-index:10002;">
            <h3>Configuración de Fechas de Cierre Contable</h3>
            <table class="tabla-fechas">
                <tr>
                    <th>Concepto</th>
                    <th>Fecha Inicio</th>
                    <th>Fecha Fin</th>
                </tr>
                <tr>
                    <td>CXC</td>
                    <td>
                        <asp:TextBox ID="txtInicioCXC" runat="server" CssClass="form-control" ReadOnly="true" 
                                     placeholder="No aplica" Style="background-color:#f5f5f5;" />
                    </td>
                    <td>
                        <asp:TextBox ID="txtFinCXC" runat="server" CssClass="form-control" />
                        <asp:CalendarExtender ID="calFinCXC" runat="server" TargetControlID="txtFinCXC" Format="yyyy-MM-dd" />
                    </td>
           
                </tr>

                <tr>
                    <td>Pagadas</td>
                    <td>
                        <asp:TextBox ID="txtInicioPagadas" runat="server" CssClass="form-control" />
                        <asp:CalendarExtender ID="calInicioPagadas" runat="server" TargetControlID="txtInicioPagadas" Format="yyyy-MM-dd" />
                    </td>
                    <td><asp:TextBox ID="txtFinPagadas" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                </tr>
                <tr>
                    <td>Doble Pago</td>
                    <td>
                        <asp:TextBox ID="txtInicioDP" runat="server" CssClass="form-control" />
                        <asp:CalendarExtender ID="calInicioDP" runat="server" TargetControlID="txtInicioDP" Format="yyyy-MM-dd" />
                    </td>
                    <td><asp:TextBox ID="txtFinDP" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                </tr>
                <tr>
                    <td>Anticipos</td>
                    <td>
                        <asp:TextBox ID="txtInicioAnticipo" runat="server" CssClass="form-control" />
                        <asp:CalendarExtender ID="calInicioAnticipo" runat="server" TargetControlID="txtInicioAnticipo" Format="yyyy-MM-dd" />
                    </td>
                    <td><asp:TextBox ID="txtFinAnticipo" runat="server" CssClass="form-control" ReadOnly="true" /></td>
                </tr>
            </table>

            <div class="modal-buttons">
                <asp:Button ID="btnAceptarFechas" runat="server" Text="Aceptar" CssClass="btn btn-primary" />
                <asp:Button ID="btnCancelarFechas" runat="server" Text="Cancelar" CssClass="btn btn-secondary" />
            </div>
        </div>
    </asp:Panel>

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