<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ConsolaAdministracion.aspx.vb" Inherits="Ffincap.ConsolaAdministracion" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css" />
    <style type="text/css">
        .nowrap-text {
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            max-width: 200px;
        }
        .contenedorBotones {
            display: flex;
            flex-direction: row;
            gap: 6px;
            align-items: center;
        }
        .myButton {
            min-width: 70px;
            padding: 4px 12px;
            cursor: pointer;
        }
        .filtrosBusqueda {
            border: none !important;
        }
        .filtrosBusqueda table {
            border: none !important;
            border-collapse: collapse !important;
        }
        .filtrosBusqueda td {
            border: none !important;
            padding: 2px 4px;
        }
        .datagridListado {
            border: none !important;
        }
        .datagridListado table {
            border: none !important;
        }
        .Grilla td {
            border: none !important;
        }
        .datagridListado table td,
        .datagridListado table th {
            border-left: none !important;
            border-right: none !important;
        }
        .datagridListado table tbody td {
            border-bottom: 1px solid #E1EEF4;
            border-left: none !important;
            border-right: none !important;
            border-top: none !important;
        }

        /* === NUEVO DISEÑO DE FILTROS === */
        .filtros-container {
            background: #f8fafc;
            border-radius: 8px;
            padding: 12px 16px;
            border: 1px solid #e2e8f0;
        }
        .fila-filtros {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 6px 14px;
        }
        .grupo-filtro {
            display: flex;
            align-items: center;
            gap: 4px;
        }
        .grupo-filtro label {
            font-size: 11px;
            font-weight: 600;
            color: #1a202c;
            white-space: nowrap;
        }
        .grupo-filtro .textBoxDatosIngreso,
        .grupo-filtro select {
            padding: 3px 6px;
            border: 1px solid #cbd5e1;
            border-radius: 4px;
            font-size: 12px;
            height: 26px;
            box-sizing: border-box;
            background: white;
        }
        .grupo-filtro .textBoxDatosIngreso:focus,
        .grupo-filtro select:focus {
            outline: none;
            border-color: #2563a8;
            box-shadow: 0 0 0 2px rgba(37, 99, 168, 0.15);
        }
        .grupo-filtro select {
            min-width: 80px;
        }

        /* Botón Más filtros */
        .btn-toggle-filtros {
            background: transparent;
            border: none;
            color: #2563a8;
            font-size: 12px;
            font-weight: 600;
            cursor: pointer;
            padding: 4px 8px;
            display: inline-flex;
            align-items: center;
            gap: 4px;
        }
        .btn-toggle-filtros:hover {
            color: #1a4d7a;
            text-decoration: underline;
        }
        .btn-toggle-filtros .flecha {
            display: inline-block;
            transition: transform 0.3s ease;
            font-size: 10px;
        }
        .btn-toggle-filtros .flecha.abierta {
            transform: rotate(180deg);
        }

        /* Filtros adicionales */
        .filtros-adicionales {
            display: none;
            padding-top: 8px;
            border-top: 1px dashed #d1d9e6;
            margin-top: 8px;
        }
        .filtros-adicionales.visible {
            display: block;
        }
        .fila-filtros-adicionales {
            display: flex;
            flex-wrap: wrap;
            align-items: center;
            gap: 6px 14px;
        }
        .separador-filtros {
            color: #94a3b8;
            font-size: 12px;
            padding: 0 2px;
        }

        .textBoxDatosIngreso {
            padding: 3px 6px;
            border: 1px solid #cbd5e1;
            border-radius: 4px;
            font-size: 12px;
            height: 26px;
            box-sizing: border-box;
            background: white;
        }
        .textBoxDatosIngreso:focus {
            outline: none;
            border-color: #2563a8;
            box-shadow: 0 0 0 2px rgba(37, 99, 168, 0.15);
        }

        .SeguFijoLabel {
            font-size: 11px;
            font-weight: 600;
            color: #1a202c;
        }

        .btn-primario {
            background: linear-gradient(135deg, #2563a8, #5b9bd9);
            color: #fff;
            border: none;
            padding: 10px 26px;
            border-radius: 9px;
            font-size: 13.5px;
            font-weight: 600;
            cursor: pointer;
            box-shadow: 0 4px 12px rgba(37, 99, 168, 0.28);
            transition: transform 0.1s ease, box-shadow 0.15s ease;
        }
        .btn-primario:hover {
            box-shadow: 0 6px 16px rgba(37, 99, 168, 0.36);
            transform: translateY(-1px);
        }
        .myButton {
            min-width: 70px;
            padding: 4px 12px;
            cursor: pointer;
        }
    </style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <table class="datagridListado" width="100%">
        <tr>
            <td>&nbsp;</td>
        </tr>

        <!-- FILTROS -->
        <tr class="filtrosBusqueda">
            <td align="center">
                <div class="filtros-container" style="width: 95%; max-width: 1200px;">

                    <!-- PRIMERA FILA DE FILTROS -->
                    <div class="fila-filtros">
                        <!-- Núm radicado -->
                        <div class="grupo-filtro">
                            <label for="txtBusNumRad">Núm radicado</label>
                            <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="110px" />
                        </div>

                        <!-- Radicado EPS -->
                        <div class="grupo-filtro">
                            <label for="txtNEps">Radicado EPS</label>
                            <asp:TextBox ID="txtNEps" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                        </div>

                        <!-- Núm identificación -->
                        <div class="grupo-filtro">
                            <label for="txtBusNumIdent">Núm identificación</label>
                            <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="110px" />
                        </div>

                        <!-- Fecha inicio -->
                        <div class="grupo-filtro">
                            <label for="txtBusFecIni">Fecha inicio</label>
                            <asp:TextBox ID="txtBusFecIni" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="110px" />
                        </div>

                        <!-- Fecha F&F -->
                        <div class="grupo-filtro">
                            <label for="txtBusFecFF">Fecha F&F</label>
                            <asp:TextBox ID="txtBusFecFF" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="110px" />
                        </div>

                        <!-- Fecha fin -->
                        <div class="grupo-filtro">
                            <label for="txtBusFecFin">Fecha fin</label>
                            <asp:TextBox ID="txtBusFecFin" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="110px" />
                        </div>

                        <!-- Botones -->
                        <div class="grupo-filtro" style="gap: 4px;">
                            <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
                            <asp:Button ID="btnLimpiar" runat="server" Text="Borrar filtros" CssClass="myButton" />
                            <button type="button" class="btn-toggle-filtros" onclick="toggleFiltros()">
                                <span id="spanFlechaFiltros" class="flecha">▼</span> Más filtros
                            </button>
                        </div>
                    </div>

                    <!-- SEGUNDA FILA - Filtros adicionales (ocultos) -->
                    <div id="filaFiltrosAdicionales" class="filtros-adicionales">
                        <div class="fila-filtros-adicionales">
                            <!-- NIT -->
                            <div class="grupo-filtro">
                                <label for="txtBusNIT">NIT</label>
                                <asp:TextBox ID="txtBusNIT" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Diagnóstico -->
                            <div class="grupo-filtro">
                                <label for="ddlBusDiag">Diagnóstico</label>
                                <asp:DropDownList ID="ddlBusDiag" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Origen -->
                            <div class="grupo-filtro">
                                <label for="ddlBusOrigen">Origen</label>
                                <asp:DropDownList ID="ddlBusOrigen" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Tipo Contingencia -->
                            <div class="grupo-filtro">
                                <label for="ddlBusTipoCont">Tipo Contingencia</label>
                                <asp:DropDownList ID="ddlBusTipoCont" runat="server" CssClass="textBoxDatosIngreso" Width="110px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Estado -->
                            <div class="grupo-filtro">
                                <label for="ddlBusEstado">Estado</label>
                                <asp:DropDownList ID="ddlBusEstado" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- EPS -->
                            <div class="grupo-filtro">
                                <label for="ddlBusEPS">EPS</label>
                                <asp:DropDownList ID="ddlBusEPS" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Entidad pago -->
                            <div class="grupo-filtro">
                                <label for="txtBusObsPago">Entidad pago</label>
                                <asp:TextBox ID="txtBusObsPago" runat="server" CssClass="textBoxDatosIngreso" Width="90px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Comprobante -->
                            <div class="grupo-filtro">
                                <label for="txtBusNumCompag">Comprobante</label>
                                <asp:TextBox ID="txtBusNumCompag" runat="server" CssClass="textBoxDatosIngreso" Width="90px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Fecha pago -->
                            <div class="grupo-filtro">
                                <label for="txtBusFecPag">Fecha pago</label>
                                <asp:TextBox ID="txtBusFecPag" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="110px" />
                            </div>

                            <span class="separador-filtros">|</span>

                            <!-- Causa devolución -->
                            <div class="grupo-filtro">
                                <label for="ddlBusCaudev">Causa devolución</label>
                                <asp:DropDownList ID="ddlBusCaudev" runat="server" CssClass="textBoxDatosIngreso" Width="110px" />
                            </div>

                            <span class="separador-filtros">|</span>

                             <!-- Causa devolución -->
                             <div class="grupo-filtro">
                                 <label for="ddlBusPag">Causa Pago</label>
                                 <asp:DropDownList ID="ddlBusPag" runat="server" CssClass="textBoxDatosIngreso" Width="110px" />
                             </div>

                             <span class="separador-filtros">|</span>

                             <!-- Causa devolución -->
                         <div class="grupo-filtro">
                             <label for="ddlBusRec">Causa Rechazo</label>
                             <asp:DropDownList ID="ddlBusRec" runat="server" CssClass="textBoxDatosIngreso" Width="110px" />
                         </div>

                         <span class="separador-filtros">|</span>

                            <!-- Observación radicación -->
                            <div class="grupo-filtro">
                                <label for="txtBusObsRad">Observación radicación</label>
                                <asp:TextBox ID="txtBusObsRad" runat="server" CssClass="textBoxDatosIngreso" Width="140px" />
                            </div>
                        </div>
                    </div>

                </div>
            </td>
        </tr>

        <!-- GRIDVIEW -->
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla"
                    DataKeyNames="NUMRAD,NIT,NUMERO_IDENTIFICACION,NO_RADICACION"
                    ForeColor="#333333" GridLines="None" ShowFooter="True" PageSize="17" Width="94%" AllowPaging="True"
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="NUMRAD" HeaderText="NUMRAD" SortExpression="NUMRAD" Visible="False" />

                        <asp:TemplateField>
                            <HeaderTemplate>
                                <asp:Label ID="lblHeaderDinamico" runat="server"></asp:Label>
                            </HeaderTemplate>
                            <ItemTemplate>
                                <asp:Label ID="lblValorDinamico" runat="server" Text='<%# Eval("VALOR_DINAMICO") %>'></asp:Label>
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                        <asp:BoundField DataField="NO_RADICACION" HeaderText="Número radicado">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Número identificación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="Nombres">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" CssClass="nowrap-text" />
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
                        <asp:BoundField DataField="FECRECEMP" HeaderText="Fecha empresa" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                 
                        <asp:BoundField DataField="DIAGNOSTICO" HeaderText="Diag">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="DESCRIPCION_TIPO_CONTINGENCIA" HeaderText="Contingencia">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NOMBRE_ENTIDAD" HeaderText="Entidad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" CssClass="nowrap-text" />
                        </asp:BoundField>
                        <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado incapacidad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALINC" HeaderText="Valor incapacidad" DataFormatString="{0:n0}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:TemplateField>
                            <HeaderTemplate>
                                <asp:CheckBox ID="chkTodos" runat="server" onclick="marcarTodos(this)" />
                            </HeaderTemplate>
                            <ItemTemplate>
                                <asp:CheckBox ID="chkSeleccionar" runat="server" CssClass="chkFila" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" Width="30px" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Pdf">
                            <ItemTemplate>
                                <asp:ImageButton ID="UnirYDescargarPdfs" runat="server"
                                    AlternateText="Selecionar"
                                    ImageAlign="Middle"
                                    CssClass="imagenGrilla"
                                    ImageUrl="~/Imagenes/pdf.png"
                                    ToolTip="Seleccionar"
                                    Height="15px"
                                    OnClick="UnirYDescargarPdfs_Click"
                                    Visible="false" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Selec">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla"
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick="imgbttDetalleSeleccion_Click" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" />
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
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="25px" Visible="false" />
                <asp:Label ID="lblError" runat="server" CssClass="errorPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" Height="20px" Visible="false" />
                <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" Height="20px" Visible="false" />
                <asp:Label ID="lblExito" runat="server" CssClass="exitoPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td>&nbsp;</td>
        </tr>
    </table>

    <div style="text-align:center; margin: 8px 0;">
        <asp:Button ID="btnEditarSeleccionados" runat="server" Text="✎ Editar seleccionados"
            CssClass="btn-primario" OnClick="btnEditarSeleccionados_Click"
            style="min-width:auto;" />
    </div>

    <asp:HiddenField ID="hdfModoEdicionRad" runat="server" Value="masivo" />

    <!-- MODAL EDICIÓN (sin cambios) -->
    <div id="modalEdicionMasiva" class="modal-overlay-edicion">
        <div class="modal-box-edicion">
            <div class="modal-header-edicion">
                <div>
                    <h3>Editar radicados</h3>
                    <asp:Label ID="lblCantidadSeleccionados" runat="server" CssClass="modal-subtitulo" />
                </div>
                <button type="button" class="btn-cerrar-x" onclick="cerrarModalEdicion()" aria-label="Cerrar">&times;</button>
            </div>
            <div class="tabs-wrapper">
                <span id="btnTabRad" class="tabBtn activo" onclick="cambiarTab('rad')">
                    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 12h6m-6 4h6M9 8h6M5 4h14a1 1 0 0 1 1 1v14a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V5a1 1 0 0 1 1-1z" /></svg>
                    Radicación
                </span>
                <span id="btnTabPag" class="tabBtn" onclick="cambiarTab('pag')">
                    <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 10h18M7 15h2m4 0h4M5 5h14a2 2 0 0 1 2 2v10a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2z" /></svg>
                    Pagos
                </span>
            </div>
            <div class="modal-body-edicion">
                <!-- TAB RADICACIÓN -->
                <div id="tabRadicacion">
                    <div class="nota-info">
                        Deja en blanco / en <strong>"-- No cambiar --"</strong> los campos que NO quieras modificar. Lo que llenes se aplicará a TODOS los seleccionados.
                    </div>
                    <div class="form-section-title">Clasificación</div>
                    <div class="form-grid form-grid-3">
                        <div class="campoEdicion">
                            <label>Estado incapacidad</label>
                            <asp:DropDownList ID="ddlEdEstado" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Diagnóstico</label>
                            <asp:DropDownList ID="ddlEdDiagnostico" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Origen enfermedad</label>
                            <asp:DropDownList ID="ddlEdOrigen" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Tipo contingencia</label>
                            <asp:DropDownList ID="ddlEdTipoContin" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Tipo atención</label>
                            <asp:DropDownList ID="ddlEdTipoAte" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Trámite</label>
                            <asp:DropDownList ID="ddlEdTramite" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Prórroga</label>
                            <asp:DropDownList ID="ddlEdProrroga" runat="server" CssClass="input-moderno">
                                <asp:ListItem Text="-- No cambiar --" Value="" />
                                <asp:ListItem Text="N" Value="N" />
                                <asp:ListItem Text="S" Value="S" />
                            </asp:DropDownList>
                        </div>
                        <div class="campoEdicion">
                            <label>Valor incapacidad</label>
                            <asp:TextBox ID="txtEdValInc" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Fecha radicación EPS</label>
                            <asp:TextBox ID="txtEdFecIncEps" runat="server" type="date" CssClass="input-moderno" />
                        </div>
                    </div>
                    <div class="form-section-title">Datos del trabajador</div>
                    <div class="form-grid form-grid-3">
                        <div class="campoEdicion">
                            <label>Número identificación empleado</label>
                            <asp:TextBox ID="txtEdNumIdentificacion" runat="server" CssClass="input-moderno input-bloqueado" ReadOnly="true" />
                        </div>
                        <div class="campoEdicion">
                            <label>Fecha inicio incapacidad</label>
                            <asp:TextBox ID="txtEdFecInicia" runat="server" type="date" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Fecha fin incapacidad</label>
                            <asp:TextBox ID="txtEdFecFinal" runat="server" type="date" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Fecha F&amp;F (recepción)</label>
                            <asp:TextBox ID="txtEdFecFF" runat="server" type="date" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Fecha recepción empresa</label>
                            <asp:TextBox ID="txtEdFecRecEmp" runat="server" type="date" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Fecha causación</label>
                            <asp:TextBox ID="txtEdFecCausacion" runat="server" type="date" CssClass="input-moderno" />
                        </div>
                    </div>
                    <div class="form-section-title">Información médica</div>
                    <div class="form-grid form-grid-3">
                        <div class="campoEdicion">
                            <label>Número radicación EPS</label>
                            <asp:TextBox ID="txtEdNumIncEps" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Nombre médico</label>
                            <asp:TextBox ID="txtEdNomMedico" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Teléfono médico</label>
                            <asp:TextBox ID="txtEdTelMedico" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>Núm. identificación médico</label>
                            <asp:TextBox ID="txtEdNumIdenMedico" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion">
                            <label>R.M. médico</label>
                            <asp:TextBox ID="txtEdRMMedico" runat="server" CssClass="input-moderno" />
                        </div>
                        <div class="campoEdicion campoEdicion-full">
                            <label>Observaciones</label>
                            <asp:TextBox ID="txtEdObserv" runat="server" CssClass="input-moderno" />
                        </div>
                    </div>
 
                    <div class="modal-footer-edicion">
                        <asp:Button ID="btnGuardarRadicacion" runat="server" Text="Guardar cambios"
                            CssClass="btn-primario" OnClick="btnGuardarRadicacion_Click" />
                    </div>
                </div>
                <!-- TAB PAGOS -->
                <div id="tabPagos" style="display:none;">
                    <div class="form-section-title">Historial de pagos</div>
                    <div class="campoEdicion" style="max-width:340px;">
                        <label>Radicado a editar pago</label>
                        <asp:DropDownList ID="ddlNumRadPago" runat="server" CssClass="input-moderno"
                            AutoPostBack="true" OnSelectedIndexChanged="ddlNumRadPago_SelectedIndexChanged" />
                    </div>
                    <div class="tabla-wrapper">
                       <asp:GridView ID="grdPagosEdit" runat="server" AutoGenerateColumns="False" CssClass="grilla-moderna"
                        DataKeyNames="IDPAGO" Width="100%"
                        OnRowEditing="grdPagosEdit_RowEditing"
                        OnRowCancelingEdit="grdPagosEdit_RowCancelingEdit"
                        OnRowUpdating="grdPagosEdit_RowUpdating"> 
                            <Columns>
                                <asp:BoundField DataField="IDPAGO" Visible="false" />
                                <asp:BoundField DataField="NUMDIAREC" HeaderText="Días rec." />
                                <asp:BoundField DataField="VALAPR" HeaderText="Valor aprobado" />
                                <asp:BoundField DataField="NUMAUTPAG" HeaderText="Núm. aut. pago" />
                                <asp:BoundField DataField="FECCOB" HeaderText="Fecha cobro"  DataFormatString="{0:yyyy-MM-dd}" ApplyFormatInEditMode="true" />
                                <asp:BoundField DataField="OBSERV" HeaderText="Observación" />
                                <asp:BoundField DataField="NUMCOMPAG" HeaderText="Comprobante" />
                                <asp:BoundField DataField="FECPAG" HeaderText="Fecha pago"  DataFormatString="{0:yyyy-MM-dd}" ApplyFormatInEditMode="true" />
                            </Columns>
                        </asp:GridView>
                    </div>
           
                    <div class="campoEdicion checkbox-linea">
                        <asp:CheckBox ID="chkActualizarEstadoPago" runat="server"
                            Text=" Recalcular también el estado de la incapacidad (pagada / pago parcial) según el nuevo valor total pagado" />
                    </div>

                    <div class="form-section-title">Datos consolidados EPS (RTAEPS)</div>
                   <div class="form-grid form-grid-3">
                    <div class="campoEdicion">
                        <label>Causal devolución</label>
                        <asp:DropDownList ID="ddlEdCaudev" runat="server" CssClass="input-moderno"
                            onchange="limpiarOtrasCausales(this, ['<%= ddlEdCaurec.ClientID %>','<%= ddlEdCaupag.ClientID %>'])" />
                    </div>
                    <div class="campoEdicion">
                        <label>Causal rechazo</label>
                        <asp:DropDownList ID="ddlEdCaurec" runat="server" CssClass="input-moderno"
                            onchange="limpiarOtrasCausales(this, ['<%= ddlEdCaudev.ClientID %>','<%= ddlEdCaupag.ClientID %>'])" />
                    </div>
                    <div class="campoEdicion">
                        <label>Causal pago</label>
                        <asp:DropDownList ID="ddlEdCaupag" runat="server" CssClass="input-moderno"
                            onchange="limpiarOtrasCausales(this, ['<%= ddlEdCaudev.ClientID %>','<%= ddlEdCaurec.ClientID %>'])" />
                    </div>
                    <div class="campoEdicion">
                        <label>Núm. autorización pago</label>
                        <asp:TextBox ID="txtRtEdNumAutPago" runat="server" CssClass="input-moderno" />
                    </div>
                    <div class="campoEdicion">
                        <label>Fecha cobro</label>
                        <asp:TextBox ID="txtRtEdFecCob" runat="server" type="date" CssClass="input-moderno" />
                    </div>
                    <div class="campoEdicion">
                        <label>Fecha pago</label>
                        <asp:TextBox ID="txtRtEdFecPag" runat="server" type="date" CssClass="input-moderno" />
                    </div>
                    <div class="campoEdicion campoEdicion-full">
                        <label>Observaciones RTAEPS</label>
                        <asp:TextBox ID="txtRtEdObserv" runat="server" CssClass="input-moderno" />
                    </div>
                </div>
                        <div style="margin-top:10px;">
                            <asp:Label ID="lblErrorModal" runat="server" CssClass="errorPersonalizado" Width="100%" Visible="false" />
                            <asp:Label ID="lblExitoModal" runat="server" CssClass="exitoPersonalizado" Width="100%" Visible="false" />
                        </div>
                        <div class="modal-footer-edicion">
                        <asp:Button ID="btnGuardarRtaeps" runat="server" Text="Guardar cambios RTAEPS"
                            CssClass="btn-primario" OnClick="btnGuardarRtaeps_Click" />
                    </div>
                </div>
            </div>
        </div>
    </div>

    <script type="text/javascript">
        function marcarTodos(origen) {
            var checks = document.getElementsByClassName('chkFila');
            for (var i = 0; i < checks.length; i++) {
                checks[i].checked = origen.checked;
    }
}
function limpiarOtrasCausales(origen, idsOtros) {
    if (origen.value !== '') {
        idsOtros.forEach(function(id) {
            var el = document.getElementById(id);
            if (el) el.selectedIndex = 0;
        });
            }
        }
        function mostrarModalEdicion() {
            document.getElementById('modalEdicionMasiva').style.display = 'flex';
        }

        function cerrarModalEdicion() {
            document.getElementById('modalEdicionMasiva').style.display = 'none';
        }

        function cambiarTab(tab) {
            document.getElementById('tabRadicacion').style.display = (tab === 'rad') ? 'block' : 'none';
            document.getElementById('tabPagos').style.display = (tab === 'pag') ? 'block' : 'none';
            document.getElementById('btnTabRad').className = (tab === 'rad') ? 'tabBtn activo' : 'tabBtn';
            document.getElementById('btnTabPag').className = (tab === 'pag') ? 'tabBtn activo' : 'tabBtn';
        }

        // === Toggle filtros adicionales ===
        function toggleFiltros() {
            var fila = document.getElementById('filaFiltrosAdicionales');
            var flecha = document.getElementById('spanFlechaFiltros');

            if (fila.classList.contains('visible')) {
                fila.classList.remove('visible');
                flecha.textContent = '▼';
                flecha.className = 'flecha';
            } else {
                fila.classList.add('visible');
                flecha.textContent = '▲';
                flecha.className = 'flecha abierta';
            }
        }

        // Mantener filtros visibles si tienen valores (al recargar la página)
        document.addEventListener('DOMContentLoaded', function () {
            var fila = document.getElementById('filaFiltrosAdicionales');
            if (!fila) return;

            var inputs = fila.querySelectorAll('input, select');
            var tieneValor = false;
            for (var i = 0; i < inputs.length; i++) {
                var val = inputs[i].value;
                if (val && val !== '' && val !== 'Todos') {
                    tieneValor = true;
                    break;
                }
            }
            if (tieneValor) {
                var flecha = document.getElementById('spanFlechaFiltros');
                fila.classList.add('visible');
                if (flecha) {
                    flecha.textContent = '▲';
                    flecha.className = 'flecha abierta';
                }
            }
        });
    </script>

    <style>
        :root {
            --azul-900: #0f2d52;
            --azul-700: #2563a8;
            --azul-600: #3b82c4;
            --azul-500: #5b9bd9;
            --azul-300: #a9cdec;
            --azul-100: #eaf3fb;
            --azul-50: #f4f9fd;
            --gris-700: #46566b;
            --gris-500: #7c8ba1;
            --gris-300: #d7e1ec;
            --blanco: #ffffff;
        }

        .modal-overlay-edicion {
            position: fixed;
            top: 0;
            left: 0;
            right: 0;
            bottom: 0;
            background: rgba(15, 45, 82, 0.45);
            backdrop-filter: blur(2px);
            display: none;
            align-items: center;
            justify-content: center;
            z-index: 9999;
            font-family: 'Segoe UI', system-ui, -apple-system, sans-serif;
        }

        .modal-box-edicion {
            background: var(--blanco);
            border-radius: 16px;
            max-width: 960px;
            width: 95%;
            max-height: 88vh;
            display: flex;
            flex-direction: column;
            overflow: hidden;
            box-shadow: 0 20px 60px rgba(15, 45, 82, 0.35);
        }

        .modal-header-edicion {
            background: linear-gradient(135deg, var(--azul-700) 0%, var(--azul-500) 100%);
            color: var(--blanco);
            padding: 20px 26px;
            display: flex;
            align-items: flex-start;
            justify-content: space-between;
        }
        .modal-header-edicion h3 {
            margin: 0 0 4px 0;
            font-size: 19px;
            font-weight: 600;
            letter-spacing: 0.2px;
        }
        .modal-subtitulo {
            color: rgba(255, 255, 255, 0.85) !important;
            font-size: 12.5px !important;
            font-weight: 400 !important;
        }
        .btn-cerrar-x {
            background: rgba(255, 255, 255, 0.18);
            border: none;
            color: #fff;
            width: 30px;
            height: 30px;
            border-radius: 50%;
            font-size: 18px;
            line-height: 1;
            cursor: pointer;
            transition: background 0.15s ease;
        }
        .btn-cerrar-x:hover {
            background: rgba(255, 255, 255, 0.32);
        }

        .tabs-wrapper {
            display: flex;
            gap: 8px;
            padding: 16px 26px 0 26px;
            background: var(--azul-50);
            border-bottom: 1px solid var(--gris-300);
        }
        .tabBtn {
            display: inline-flex;
            align-items: center;
            gap: 6px;
            padding: 9px 18px;
            border-radius: 10px 10px 0 0;
            background: transparent;
            color: var(--gris-500);
            font-size: 13.5px;
            font-weight: 600;
            cursor: pointer;
            border: 1px solid transparent;
            border-bottom: none;
            transition: all 0.15s ease;
        }
        .tabBtn:hover {
            color: var(--azul-700);
        }
        .tabBtn.activo {
            background: var(--blanco);
            color: var(--azul-700);
            border-color: var(--gris-300);
            box-shadow: 0 -2px 6px rgba(15, 45, 82, 0.04);
        }
        .tabBtn svg {
            flex-shrink: 0;
        }

        .modal-body-edicion {
            padding: 22px 26px;
            overflow-y: auto;
            background: var(--blanco);
        }

        .nota-info {
            background: var(--azul-100);
            border: 1px solid var(--azul-300);
            color: var(--azul-900);
            font-size: 12.5px;
            padding: 10px 14px;
            border-radius: 10px;
            margin-bottom: 18px;
        }

        .form-section-title {
            font-size: 11.5px;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.6px;
            color: var(--azul-700);
            margin: 22px 0 10px 0;
            padding-bottom: 6px;
            border-bottom: 1px solid var(--azul-100);
        }
        .form-section-title:first-of-type {
            margin-top: 4px;
        }

        .form-grid {
            display: grid;
            gap: 14px 18px;
        }
        .form-grid-3 {
            grid-template-columns: repeat(3, 1fr);
        }
        .form-grid-2 {
            grid-template-columns: repeat(2, 1fr);
        }

        .campoEdicion label {
            display: block;
            font-size: 11.5px;
            font-weight: 600;
            color: var(--gris-700);
            margin-bottom: 5px;
        }
        .campoEdicion-full {
            grid-column: 1 / -1;
        }

        .input-moderno {
            width: 100%;
            box-sizing: border-box;
            padding: 8px 11px;
            border: 1px solid var(--gris-300);
            border-radius: 8px;
            background: var(--azul-50);
            color: var(--azul-900);
            font-size: 13.5px;
            transition: border-color 0.15s ease, box-shadow 0.15s ease, background 0.15s ease;
        }
        .input-moderno:focus {
            outline: none;
            border-color: var(--azul-500);
            background: var(--blanco);
            box-shadow: 0 0 0 3px rgba(91, 155, 217, 0.25);
        }
        .input-bloqueado {
            background: var(--gris-300) !important;
            color: var(--gris-500);
            cursor: not-allowed;
        }

        .checkbox-linea {
            background: var(--azul-50);
            border: 1px solid var(--azul-100);
            border-radius: 10px;
            padding: 10px 14px;
            font-size: 13px;
            color: var(--gris-700);
            margin-top: 6px;
        }

        .tabla-wrapper {
            border: 1px solid var(--gris-300);
            border-radius: 10px;
            overflow: hidden;
            margin: 12px 0 16px 0;
        }
        .grilla-moderna {
            border-collapse: collapse;
            width: 100%;
            font-size: 12.5px;
        }
        .grilla-moderna th {
            background: var(--azul-100);
            color: var(--azul-900);
            font-weight: 700;
            text-transform: uppercase;
            font-size: 10.5px;
            letter-spacing: 0.4px;
            padding: 10px 8px;
            border-bottom: 1px solid var(--gris-300);
        }
        .grilla-moderna td {
            padding: 8px;
            border-bottom: 1px solid var(--azul-100);
            color: var(--gris-700);
        }
        .grilla-moderna tr:hover td {
            background: var(--azul-50);
        }

        .modal-footer-edicion {
            display: flex;
            justify-content: flex-end;
            padding-top: 18px;
            margin-top: 6px;
            border-top: 1px solid var(--azul-100);
        }

        @media (max-width: 720px) {
            .form-grid-3,
            .form-grid-2 {
                grid-template-columns: 1fr;
            }
            .fila-filtros {
                flex-direction: column;
                align-items: stretch;
            }
            .grupo-filtro {
                flex-wrap: wrap;
            }
            .fila-filtros-adicionales {
                flex-direction: column;
                align-items: stretch;
            }
            .separador-filtros {
                display: none;
            }
        }
    </style>
</asp:Content>