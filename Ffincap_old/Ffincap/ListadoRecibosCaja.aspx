<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoRecibosCaja.aspx.vb" Inherits="Ffincap.ListadoRecibosCaja" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
<style>
    .badge-estado {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 12px;
        font-size: 12px;
        font-weight: 600;
        letter-spacing: 0.3px;
    }

    .modal-overlay {
        display: none;
        position: fixed;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background-color: rgba(0,0,0,0.5);
        z-index: 1000;
        align-items: center;
        justify-content: center;
    }

    .modal-overlay.show {
        display: flex;
    }

    .modal-box {
        background-color: #fff;
        padding: 25px 30px;
        border-radius: 8px;
        box-shadow: 0 4px 12px rgba(0,0,0,0.25);
        width: 400px;
        max-width: 90%;
    }

    .modal-title {
        font-size: 18px;
        font-weight: 700;
        margin-bottom: 15px;
        border-bottom: 1px solid #ddd;
        padding-bottom: 10px;
    }

    .modal-field {
        margin-bottom: 12px;
        display: flex;
        flex-direction: column;
        gap: 4px;
    }

    .modal-field label {
        font-size: 13px;
        font-weight: 600;
        color: #555;
    }

    .modal-footer {
        margin-top: 20px;
        display: flex;
        justify-content: flex-end;
        gap: 10px;
    }

    .btn-modal-cerrar {
        padding: 6px 16px;
        border: 1px solid #ccc;
        background-color: #f5f5f5;
        border-radius: 4px;
        cursor: pointer;
    }

    .btn-modal-cerrar:hover {
        background-color: #e9e9e9;
    }
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
       <%-- Hidden fields --%>
   <asp:HiddenField ID="hfNumeroIdent" runat="server" />
    <asp:HiddenField ID="hfReciboCaja" runat="server" />
<asp:HiddenField ID="hfNitOriginal" runat="server" />
    <asp:HiddenField ID="hfNombreEntidadOriginal" runat="server" />
    <asp:HiddenField ID="hfDevReciboCaja" runat="server" />
<asp:HiddenField ID="hfDevNit" runat="server" />
<asp:HiddenField ID="hfDevNombreEntidad" runat="server" />
   <%-- ===== MODAL EDITAR EMPLEADO ===== --%>
 <div id="modalEditar" class="modal-overlay">
    <div class="modal-box">
        <div class="modal-title">Modificar Recibo de Caja</div>

        <div class="modal-field">
            <label>Recibo Caja:</label>
            <asp:TextBox ID="txtModalReciboCaja" runat="server" CssClass="textBoxDatosIngreso"  Width="220px" />
        </div>
        <div class="modal-field">
            <label>NIT:</label>
            <asp:TextBox ID="txtModalNit" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
        </div>
        <div class="modal-field">
            <label>Fecha Pago:</label>
            <asp:TextBox ID="txtModalFechaPago" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="220px" />
        </div>
        <div class="modal-field">
            <label>Nombre Entidad:</label>
            <asp:TextBox ID="txtModalNombreEntidad" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
        </div>
        <div class="modal-field">
            <label>Valor Pagado:</label>
            <asp:TextBox ID="txtModalValorPagado" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
        </div>

        <div class="modal-footer">
            <button type="button" class="btn-modal-cerrar" onclick="cerrarModalEditar()">Cancelar</button>
            <asp:Button ID="btnActualizarModal" runat="server" Text="Guardar cambios"
                CssClass="myButton" OnClick="btnActualizarModal_Click" />
        </div>
    </div>
</div>
    
    <div id="modalDevolver" class="modal-overlay">
    <div class="modal-box" style="width:650px;">
        <div class="modal-title">Confirmar Devolución de Recibo</div>
        <p style="font-size:13px; color:#555;">
            Se encontraron los siguientes registros asociados a este recibo de caja.
            Al aceptar, todos pasarán a estado <strong>14 (Devuelto)</strong>.
        </p>

        <asp:GridView ID="grdDetalleDevolver" runat="server" AutoGenerateColumns="False"
            CssClass="Grilla" ForeColor="#333333" GridLines="None" Width="100%"
            AllowPaging="True" PageSize="10"
            OnPageIndexChanging="grdDetalleDevolver_PageIndexChanging">
            <AlternatingRowStyle CssClass="alt" />
            <HeaderStyle HorizontalAlign="Center" />
            <RowStyle HorizontalAlign="Left" />
            <PagerStyle CssClass="pgr" />
            <Columns>
                <asp:BoundField DataField="NUMRAD" HeaderText="No. Rad">
                    <HeaderStyle HorizontalAlign="Center" />
                    <ItemStyle HorizontalAlign="Center" />
                </asp:BoundField>
                <asp:BoundField DataField="NO_RADICACION" HeaderText="No. Radicación">
                    <HeaderStyle HorizontalAlign="Center" />
                    <ItemStyle HorizontalAlign="Center" />
                </asp:BoundField>
                <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado Actual">
                    <HeaderStyle HorizontalAlign="Center" />
                    <ItemStyle HorizontalAlign="Center" />
                </asp:BoundField>
                <asp:BoundField DataField="OBSERV" HeaderText="Observación">
                    <HeaderStyle HorizontalAlign="Center" />
                    <ItemStyle HorizontalAlign="Left" />
                </asp:BoundField>
                <asp:BoundField DataField="VALAPR" HeaderText="Valor Aprobado" DataFormatString="{0:N0}">
                    <HeaderStyle HorizontalAlign="Center" />
                    <ItemStyle HorizontalAlign="Right" />
                </asp:BoundField>
                <asp:BoundField DataField="FECPAG" HeaderText="Fecha Pago" DataFormatString="{0:dd/MM/yyyy}">
                    <HeaderStyle HorizontalAlign="Center" />
                    <ItemStyle HorizontalAlign="Center" />
                </asp:BoundField>
            </Columns>
        </asp:GridView>

        <div class="modal-footer">
            <button type="button" class="btn-modal-cerrar" onclick="cerrarModalDevolver()">Cancelar</button>
            <asp:Button ID="btnAceptarDevolver" runat="server" Text="Aceptar"
                CssClass="myButton" OnClick="btnAceptarDevolver_Click"
                OnClientClick="return confirm('¿Confirma que desea devolver este recibo? Esta acción no se puede deshacer.');" />
        </div>
    </div>
</div>
<script type="text/javascript">
    function abrirModalDevolver() {
        var m = document.getElementById('modalDevolver');
        if (m) { m.classList.add('show'); m.style.display = 'flex'; }
    }
    function cerrarModalDevolver() {
        var m = document.getElementById('modalDevolver');
        if (m) { m.classList.remove('show'); m.style.display = ''; }
    }
</script>
    <script type="text/javascript">
         function cerrarModalEditar() {
             var m = document.getElementById('modalEditar');
             if (m) {
                 m.classList.remove('show');
                 m.style.display = '';
             }
         }
         document.addEventListener('click', function (e) {
             var modal = document.getElementById('modalEditar');
             if (modal && modal.classList.contains('show') && e.target === modal) {
                 cerrarModalEditar();
             }
         });
</script>
    <table class="datagridListado" width="100%">
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td align="center">
                <asp:Label ID="lblRecibo" runat="server" Text="Recibo Caja: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusqueda" runat="server" CssClass="textBoxDatosIngreso" Width="10%" />
                <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso"
                    Width="160px" AutoPostBack="True" />
                    <asp:Label ID="lblEntidad" runat="server" Text="Entidad: *" CssClass="SeguFijoLabel" />
                <asp:DropDownList ID="ddlEntidad" runat="server" CssClass="textBoxDatosIngreso"
                    Width="160px" AutoPostBack="True" />
                <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd"
                    CssClass="textBoxDatosIngreso" Width="10%" />
  
<asp:Label ID="lblEstado" runat="server" Text="Estado: " CssClass="SeguFijoLabel" />
<asp:DropDownList ID="ddlEstado" runat="server" CssClass="textBoxDatosIngreso" Width="120px">
    <asp:ListItem Text="-- Todos --" Value="" />
    <asp:ListItem Text="Completo" Value="Completo" />
    <asp:ListItem Text="Incompleto" Value="Incompleto" />
    <asp:ListItem Text="Sin cargar" Value="Sin cargar" />
    <asp:ListItem Text="Pendiente" Value="Pendiente" />
</asp:DropDownList>
                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>
        </tr>
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False"
                    CellPadding="4" CssClass="Grilla" DataKeyNames="RECIBO_CAJA"
                    ForeColor="#333333" GridLines="None" ShowFooter="True"
                    PageSize="15" Width="80%" AllowPaging="True"
                    OnPageIndexChanging="grdConfi_PageIndexChanging"
                    OnRowDataBound="grdConfi_RowDataBound">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="RECIBO_CAJA" HeaderText="RECIBO_CAJA"
                            SortExpression="RECIBO_CAJA" Visible="False" />
                        <asp:BoundField DataField="RECIBO_CAJA" HeaderText="Recibo Caja">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NIT" HeaderText="NIT">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_PAGO" HeaderText="Fecha Pago"
                            DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NOMBRE_ENTIDAD" HeaderText="Entidad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALOR_PAGADO" HeaderText="Valor Pagado"
                            DataFormatString="{0:N0}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Right" />
                        </asp:BoundField>       
                        <asp:TemplateField HeaderText="Estado Pago">
                            <ItemTemplate>
                                <asp:Label ID="lblEstadoPago" runat="server"
                                    CssClass="badge-estado" Text="" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Seleccionar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server"
                                    AlternateText="Seleccionar" ImageAlign="Middle"
                                    CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png"
                                    ToolTip="Seleccionar" Height="15px"
                                    OnClick="imgbttDetalleSeleccion_Click" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                <asp:TemplateField HeaderText="Editar">
    <ItemTemplate>
        <asp:ImageButton ID="imgbttEditar" runat="server"
            AlternateText="Editar" ImageAlign="Middle" CssClass="imagenGrilla"
            ImageUrl="~/Imagenes/editar.png" ToolTip="Editar registro"
            Height="15px"
            CommandName="SeleccionarFila"
            CommandArgument='<%# Eval("RECIBO_CAJA") & "|" & Eval("NIT") & "|" & Eval("NOMBRE_ENTIDAD") %>' />
    </ItemTemplate>
    <HeaderStyle HorizontalAlign="Center"/>
    <ItemStyle HorizontalAlign="Center" />
</asp:TemplateField>
                           <asp:TemplateField HeaderText="Devolver">
    <ItemTemplate>
        <asp:ImageButton ID="imgbttCargar" runat="server"
            AlternateText="Devolver" ImageAlign="Middle" CssClass="imagenGrilla"
            ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Devolver recibo"
            Height="15px"
            CommandName="DevolverFila"
            CommandArgument='<%# Eval("RECIBO_CAJA") & "|" & Eval("NIT") & "|" & Eval("NOMBRE_ENTIDAD") %>' />
    </ItemTemplate>
    <HeaderStyle HorizontalAlign="Center"/>
    <ItemStyle HorizontalAlign="Center" />
</asp:TemplateField>
                    </Columns>
                   <FooterStyle CssClass="footer" />
                    <HeaderStyle HorizontalAlign="Center" />
                    <PagerStyle CssClass="pgr" />
                    <RowStyle HorizontalAlign="Left" />
                </asp:GridView>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg"
                    Height="25px" Visible="false" />
                <asp:Label ID="lblError" runat="server" CssClass="errorPersonalizado"
                    Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg"
                    Height="20px" Visible="false" />
                <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaPersonalizado"
                    Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png"
                    Height="20px" Visible="false" />
                <asp:Label ID="lblExito" runat="server" CssClass="exitoPersonalizado"
                    Width="90%" Visible="false" />
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
    </table>
    <!-- Modal para mostrar detalle de pagos -->
<div id="modalDetallePagos" class="modal" style="display:none; position:fixed; top:0; left:0; width:100%; height:100%; background-color:rgba(0,0,0,0.5); z-index:1000;">
    <div style="background-color:#fff; margin:5% auto; padding:20px; width:80%; border-radius:8px; box-shadow:0 4px 8px rgba(0,0,0,0.2);">
        <div style="display:flex; justify-content:space-between; align-items:center; border-bottom:1px solid #ccc; padding-bottom:10px; margin-bottom:15px;">
            <h3>Detalle de Pagos Asociados</h3>
            <span onclick="cerrarModal()" style="cursor:pointer; font-size:24px; font-weight:bold;">&times;</span>
        </div>
       <asp:GridView ID="grdDetallePagos" runat="server" AutoGenerateColumns="False"
    CssClass="Grilla" ForeColor="#333333" GridLines="None" Width="100%"
    AllowPaging="True" PageSize="15"
    OnPageIndexChanging="grdDetallePagos_PageIndexChanging">
    <AlternatingRowStyle CssClass="alt" />
    <HeaderStyle HorizontalAlign="Center" />
    <RowStyle HorizontalAlign="Left" />
    <PagerStyle CssClass="pgr" />
    <Columns>
        <asp:BoundField DataField="NUMCOMPAG" HeaderText="Recibo Caja">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>
        <asp:BoundField DataField="NO_RADICACION" HeaderText="No. Radicación">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>
        <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>
        <asp:BoundField DataField="NUMRAD" HeaderText="No. Rad">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>
        <asp:BoundField DataField="FECPAG" HeaderText="Fecha Pago"
            DataFormatString="{0:dd/MM/yyyy}">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>
        <asp:BoundField DataField="VALAPR" HeaderText="Valor Aprobado"
            DataFormatString="{0:N0}">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Right" />
        </asp:BoundField>
        <asp:BoundField DataField="OBSERV" HeaderText="Observación">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Left" />
        </asp:BoundField>
    </Columns>
</asp:GridView>
        <div style="text-align:right; margin-top:15px;">
            <asp:Button ID="btnCerrarModal" runat="server" Text="Cerrar" CssClass="myButton" OnClientClick="cerrarModal(); return false;" />
        </div>
    </div>
</div>

<script type="text/javascript">
    function abrirModal() {
        document.getElementById('modalDetallePagos').style.display = 'block';
    }
    function cerrarModal() {
        document.getElementById('modalDetallePagos').style.display = 'none';
    }

    window.onload = function () {
        var mantener = '<%= If(Session("modalAbierto") IsNot Nothing AndAlso Session("modalAbierto").ToString() = "1", "1", "0") %>';
        if (mantener === '1') {
            abrirModal();
        }
        var mantenerDev = '<%= If(Session("modalDevolverAbierto") IsNot Nothing AndAlso Session("modalDevolverAbierto").ToString() = "1", "1", "0") %>';
        if (mantenerDev === '1') {
            abrirModalDevolver();
        }
    };
</script>
</asp:Content>
