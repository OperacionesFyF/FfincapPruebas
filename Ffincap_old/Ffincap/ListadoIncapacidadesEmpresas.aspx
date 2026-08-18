<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoIncapacidadesEmpresas.aspx.vb" Inherits="Ffincap.ListadoIncapacidadesEmpresas" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilosE.css" />
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/modalDetalle.css" />
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
        <asp:ScriptManager ID="ScriptManager1" runat="server" EnablePartialRendering="true" />

    <table class="datagridListado" >
        <!-- Filtros compactos -->
        <tr class="filtrosBusqueda">
            <td align="center">
                <div class="barraFiltros">
                    <span class="campo">
                        <asp:Label ID="lblBusNumRad" runat="server" Text="Secuencial:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" />
                    </span>
                      <span class="campo">
                      <asp:Label ID="lblNombre" runat="server" Text="Nombre:" CssClass="SeguFijoLabel" />
                      <asp:TextBox ID="txtNombre" runat="server" CssClass="textBoxDatosIngreso" />
                  </span>

         <asp:Label ID="lblOrigen" runat="server" Text="Contingencia:" CssClass="SeguFijoLabel" />
         <asp:DropDownList ID="ddlOrigen" runat="server" CssClass="textBoxDatosIngreso" Width="100px">
         </asp:DropDownList>

                    <span class="campo">
                        <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" />
                    </span>
                    <span class="campo">
                        <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha inicio:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" />
                    </span>
                    <span class="campo">
                        <asp:Label ID="lblBusFecFF" runat="server" Text="Fecha Fin:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtBusFecFF" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" />
                    </span>
                    <span class="campoBoton">
                        <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
                    </span>
                </div>
            </td>
        </tr>

        <!-- Grid con paginación -->
        <tr>
            <td align="center">
                <div class="table-responsive">
                    <asp:UpdatePanel ID="upnlGrid" runat="server" UpdateMode="Conditional">
                        <ContentTemplate>
                         <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla"
                                DataKeyNames="NUMRAD,NIT,NUMERO_IDENTIFICACION,NO_RADICACION" ForeColor="#333333" GridLines="None" ShowFooter="False" PageSize="15"
                                AllowPaging="True" OnPageIndexChanging="grdConfi_PageIndexChanging">
                                <AlternatingRowStyle CssClass="alt" />
                                <Columns>
                                    <asp:BoundField DataField="NUMRAD" HeaderText="NUMRAD" SortExpression="NUMRAD" Visible="False" />
                            <asp:BoundField DataField="NIT" HeaderText="Nit" Visible="true">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" CssClass="nit-columna" />
                                </asp:BoundField>
                                   
                                    <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="No.Identificación" >
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>   
                                             <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="Nombres">
                                    <HeaderStyle HorizontalAlign="Left" />
                                    <ItemStyle HorizontalAlign="Left" CssClass="nombre-columna" />
                                </asp:BoundField>
                                    <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="Fecha inicio" DataFormatString="{0:dd/MM/yyyy}">
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>
                                    <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="Fecha final" DataFormatString="{0:dd/MM/yyyy}">
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>
                                  
                                    <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="Días">
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>
                                    <asp:BoundField DataField="DIAGNOSTICO" HeaderText="Diagnóstico">
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>
                                    <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado">
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>
                                     <asp:BoundField DataField="TXTMEDTELCTO" HeaderText="Secuencial"  >
                                     <HeaderStyle HorizontalAlign="Center" />
                                     <ItemStyle HorizontalAlign="Center" />
                                 </asp:BoundField>
                                    <asp:BoundField DataField="VALINC" HeaderText="Valor incap" DataFormatString="{0:n0}">
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>
                                    <asp:BoundField DataField="VALAPR" HeaderText="Valor Pagado" DataFormatString="{0:n0}">
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:BoundField>
                                    <asp:TemplateField HeaderText="Selec">
                                        <ItemTemplate>
                                            <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server" AlternateText="Seleccionar" ImageAlign="Middle"
                                                CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px"
                                                OnClick="imgbttDetalleSeleccion_Click" CausesValidation="false" />
                                        </ItemTemplate>
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:TemplateField>
                                    <asp:TemplateField HeaderText="pdf">
                                        <ItemTemplate>
                                            <asp:ImageButton ID="UnirYDescargarPdfs" runat="server"
                                                AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla"
                                                ImageUrl="~/Imagenes/pdf.png" ToolTip="Seleccionar" Height="15px"
                                                OnClick="UnirYDescargarPdfs_Click" Visible="false" />
                                        </ItemTemplate>
                                        <HeaderStyle HorizontalAlign="Center" />
                                        <ItemStyle HorizontalAlign="Center" />
                                    </asp:TemplateField>
                                </Columns>
                                <HeaderStyle HorizontalAlign="Center" />
                                <PagerStyle CssClass="pgr" />
                                <PagerSettings Mode="NumericFirstLast" Position="Bottom" />
                                <RowStyle HorizontalAlign="Left" />
                            </asp:GridView>
                        </ContentTemplate>
                    </asp:UpdatePanel>
                </div>
            </td>
        </tr>

        <!-- Mensajes centrados -->
        <tr>
            <td>
                <div class="mensajes-container">
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="18px" Visible="false" />
                    <asp:Label ID="lblError" runat="server" CssClass="errorPersonalizado" Visible="false" />
                </div>
            </td>
        </tr>
        <tr>
            <td>
                <div class="mensajes-container">
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" Height="16px" Visible="false" />
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaPersonalizado" Visible="false" />
                </div>
            </td>
        </tr>
        <tr>
            <td>
                <div class="mensajes-container">
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" Height="16px" Visible="false" />
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoPersonalizado" Visible="false" />
                </div>
            </td>
        </tr>
    </table>


    <div class="modal-overlay-detalle" id="modalOverlayDetalle">
        <div class="modal-box-detalle">
            <asp:UpdatePanel ID="upnlModal" runat="server" UpdateMode="Conditional">
                <ContentTemplate>
                    <div class="modal-header-detalle">
                        <h3>Detalle de incapacidad</h3>
                        <button type="button" class="modal-close-detalle" onclick="cerrarModalDetalle()">&times;</button>
                    </div>
                    <div class="modal-body-detalle">
                        <asp:Label ID="lblErrorModal" runat="server" CssClass="errorPersonalizado" Visible="false" />

                        <div class="grid-detalle">
                            <div class="campo-detalle"><span class="etiqueta">Nit / Empresa</span><asp:Label ID="lblMNit" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">N.º Identificación</span><asp:Label ID="lblMIdentificacion" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">N.º Incapacidad</span><asp:Label ID="lblMNumIncap" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Nombre</span><asp:Label ID="lblMNombre" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Fecha recepción</span><asp:Label ID="lblMFecRecepcion" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Fecha inicio</span><asp:Label ID="lblMFecInicio" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Fecha fin</span><asp:Label ID="lblMFecFin" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Días incapacidad</span><asp:Label ID="lblMDias" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">EPS</span><asp:Label ID="lblMEps" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">ARL</span><asp:Label ID="lblMArl" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Contingencia</span><asp:Label ID="lblMContingencia" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Diagnóstico</span><asp:Label ID="lblMDiagnostico" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Causal devolución</span><asp:Label ID="lblMDevolucion" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Estado</span><asp:Label ID="lblMEstado" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Fecha causación</span><asp:Label ID="lblMFecCausacion" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Valor incapacidad</span><asp:Label ID="lblMValorIncap" runat="server" CssClass="valor" /></div>
                           <div class="campo-detalle"><span class="etiqueta">Días reconocidos</span><asp:Label ID="lblMDiasRec" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Valor pagado</span><asp:Label ID="lblMValorPag" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Fecha pago</span><asp:Label ID="lblMFecPag" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Recibo de caja</span><asp:Label ID="lblMRecibo" runat="server" CssClass="valor" /></div>
                            <div class="campo-detalle"><span class="etiqueta">Entidad pago</span><asp:Label ID="lblMEntidad" runat="server" CssClass="valor" /></div>

                            <asp:Panel ID="pnlDesglosePagosModal" runat="server" CssClass="campo-detalle desglose-pagos-modal" Visible="false">
                                <span class="etiqueta">Pagos Registrados</span>
                                <table class="tabla-pagos-modal">
                                    <thead>
                                        <tr>
                                            <th>Días rec.</th>
                                            <th>Valor aprobado</th>
                                            <th>Fecha pago</th>
                                            <th>Comprobante</th>
                                            <th>Entidad</th>
                                        </tr>
                                    </thead>
                                    <tbody>
                                        <asp:Repeater ID="rptPagosModal" runat="server">
                                            <ItemTemplate>
                                                <tr>
                                                    <td><%# Eval("NUMDIAREC") %></td>
                                                    <td><%# Eval("VALAPR", "{0:n0}") %></td>
                                                    <td><%# Eval("FECPAG", "{0:dd/MM/yyyy}") %></td>
                                                    <td><%# Eval("NUMCOMPAG") %></td>
                                                    <td><%# Eval("OBSERV") %></td>
                                                </tr>
                                            </ItemTemplate>
                                        </asp:Repeater>
                                    </tbody>
                                </table>
                            </asp:Panel>
                        </div>
                    </div>
                    <div class="modal-footer-detalle">
                        <asp:Button ID="btnDescargarPdfModal" runat="server" Text="📄 Descargar PDF" CssClass="myButton"
                            OnClick="btnDescargarPdfModal_Click" CausesValidation="false" />
                        <asp:Button ID="btnCerrarModal" runat="server" Text="Cerrar" CssClass="myButton" CausesValidation="false"
                            OnClientClick="cerrarModalDetalle(); return false;" />
                    </div>
                </ContentTemplate>
                <Triggers>
                    <asp:PostBackTrigger ControlID="btnDescargarPdfModal" />
                </Triggers>
            </asp:UpdatePanel>

            <!-- Campo oculto con NUMRAD seleccionado, útil para el botón de descarga -->
            <asp:HiddenField ID="hfNumRadSeleccionado" runat="server" />
        </div>
    </div>

    <script type="text/javascript">
        function abrirModalDetalle() {
            document.getElementById('modalOverlayDetalle').classList.add('active');
        }
        function cerrarModalDetalle() {
            document.getElementById('modalOverlayDetalle').classList.remove('active');
        }
        // Cierra el modal si se hace click fuera del cuadro
        document.addEventListener('click', function (e) {
            var overlay = document.getElementById('modalOverlayDetalle');
            if (e.target === overlay) {
                cerrarModalDetalle();
            }
        });

        if (window.Sys && Sys.WebForms && Sys.WebForms.PageRequestManager) {
            Sys.WebForms.PageRequestManager.getInstance().add_endRequest(function (sender, args) {
                if (sender.get_isInAsyncPostBack !== undefined) {
                    var overlay = document.getElementById('modalOverlayDetalle');
                    if (overlay && overlay.getAttribute('data-mantener-abierto') === 'true') {
                        abrirModalDetalle();
                    }
                }
            });
        }
    </script>

</asp:Content>