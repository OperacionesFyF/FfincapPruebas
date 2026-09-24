<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoHistoricoHusi.aspx.vb" Inherits="Ffincap.ListadoHistoricoHusi" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
	<link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css" />
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap-grid.min.css" rel="stylesheet">
<link href="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/css/bootstrap-utilities.min.css" rel="stylesheet">

<!-- Y para los tabs, agregar solo el JS -->
<script src="https://cdn.jsdelivr.net/npm/bootstrap@5.3.3/dist/js/bootstrap.bundle.min.js"></script>
	<style type="text/css">
.nav {
    display: flex;
    flex-wrap: wrap;
    padding-left: 0;
    margin-bottom: 0;
    list-style: none;
}
.nav-tabs {
    border-bottom: 1px solid #dee2e6;
}
.nav-item {
    margin-bottom: -1px;
}
.nav-link {
    display: block;
    padding: 0.5rem 1rem;
    color: #0d6efd;
    text-decoration: none;
    transition: color 0.15s ease-in-out, background-color 0.15s ease-in-out, border-color 0.15s ease-in-out;
    background: none;
    border: 0;
    cursor: pointer;
}
.nav-tabs .nav-link {
    margin-bottom: -1px;
    background: none;
    border: 1px solid transparent;
    border-top-left-radius: 0.25rem;
    border-top-right-radius: 0.25rem;
    color: #495057;
}
.nav-tabs .nav-link:hover {
    border-color: #e9ecef #e9ecef #dee2e6;
    isolation: isolate;
    background-color: #f8f9fa;
}
.nav-tabs .nav-link.active {
    color: #495057;
    background-color: #fff;
    border-color: #dee2e6 #dee2e6 #fff;
    font-weight: 600;
}
/* Estilos para el contenido de tabs */
.tab-content {
    background-color: #f8f9fa;
}
.tab-pane {
    display: none;
}
.tab-pane.active {
    display: block;
}
.fade {
    transition: opacity 0.15s linear;
}
.fade:not(.show) {
    opacity: 0;
}

.fade.show {
    opacity: 1;
}

/* Utilidades de Bootstrap necesarias */
.border {
    border: 1px solid #dee2e6 !important;
}
.p-3 {
    padding: 1rem !important;
}
.bg-light {
    background-color: #f8f9fa !important;
}
.rounded-bottom {
    border-bottom-right-radius: 0.25rem !important;
    border-bottom-left-radius: 0.25rem !important;
}
.shadow-sm {
    box-shadow: 0 0.125rem 0.25rem rgba(0, 0, 0, 0.075) !important;
}
.mt-3 {
    margin-top: 1rem !important;
}
.mt-4 {
    margin-top: 1.5rem !important;
}
.mb-3 {
    margin-bottom: 1rem !important;
}
.d-flex {
    display: flex !important;
}
.justify-content-center {
    justify-content: center !important;
}

.gap-3 {
    gap: 1rem !important;
}
/* Estilos de grid que necesitas */
.row {
    display: flex;
    flex-wrap: wrap;
    margin-right: -0.75rem;
    margin-left: -0.75rem;
    gap: 15px; 
}
.col-md-3 {
    flex: 0 0 auto;
    width: 24%;
    padding-right: 0.75rem;
    padding-left: 0.75rem;
    margin-bottom: 20px;
}
.col-md-4 {
    flex: 0 0 auto;
    width: 33.333333%;
    padding-right: 0.75rem;
    padding-left: 0.75rem;
}
.col-md-6 {
    flex: 0 0 auto;
    width: 50%;
    padding-right: 0.75rem;
    padding-left: 0.75rem;
}
/* Responsive */
@media (max-width: 768px) {
    .col-md-3, .col-md-4, .col-md-6 {
        width: 100%;
    }
}
.form-control {
    display: block;
    width: 100%;
    padding: 0.375rem 0.75rem;
    margin: 0.5rem 0;
    font-size: 1rem;
    font-weight: 300;
    line-height: 1.5;
    color: #212529;
    background-color: #fff;
    background-clip: padding-box;
    border: 1px solid #ced4da;
    appearance: none;
    border-radius: 0.25rem;
    transition: border-color 0.15s ease-in-out, box-shadow 0.15s ease-in-out;
}
.form-control:focus {
    color: #212529;
    background-color: #fff;
    border-color: #86b7fe;
    outline: 0;
    box-shadow: 0 0 0 0.25rem rgba(13, 110, 253, 0.25);
}
/* Estilos para labels */
label {
    display: inline-block;
    margin-bottom: 0.5rem;
    font-weight: 500;
    color: #333;
}
/* Estilos para botones */
.btn {
    display: inline-block;
    font-weight: 400;
    line-height: 1.5;
    color: #212529;
    text-align: center;
    text-decoration: none;
    vertical-align: middle;
    cursor: pointer;
    user-select: none;
    background-color: transparent;
    border: 1px solid transparent;
    padding: 0.375rem 0.75rem;
    font-size: 1rem;
    border-radius: 0.25rem;
    transition: color 0.15s ease-in-out, background-color 0.15s ease-in-out, border-color 0.15s ease-in-out, box-shadow 0.15s ease-in-out;
}
.btn-primary {
    color: #fff;
    background-color: #0d6efd;
    border-color: #0d6efd;
}
.btn-primary:hover {
    color: #fff;
    background-color: #0b5ed7;
    border-color: #0a58ca;
}
.btn-secondary {
    color: #fff;
    background-color: #6c757d;
    border-color: #6c757d;
}
.btn-secondary:hover {
    color: #fff;
    background-color: #5c636a;
    border-color: #565e64;
}
.px-4 {
    padding-left: 1.5rem !important;
    padding-right: 1.5rem !important;
}
/* Container */
.container {
    width: 100%;
    padding-right: 0.75rem;
    padding-left: 0.75rem;
    margin-right: auto;
    margin-left: auto;
}
@media (min-width: 1200px) {
    .container {
        max-width: 1140px;
    }
}
	.SeguFijoLabel {
		font-size: 14px;
		font-weight: 600;
		color: #333;
		margin-bottom: 5px;
	}
	</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <asp:Panel ID="pnlContenido" runat="server">
    <div class="container mt-4">
        <!-- Tabs de navegación -->
        <ul class="nav nav-tabs" id="filtrosTabs" role="tablist">
            <li class="nav-item" role="presentation">
                <button class="nav-link active" id="tab-general" data-bs-toggle="tab" data-bs-target="#general" type="button" role="tab">General</button>
            </li>
            <li class="nav-item" role="presentation">
                <button class="nav-link" id="tab-empresa" data-bs-toggle="tab" data-bs-target="#Pagos" type="button" role="tab">Pagos</button>
            </li>
            <li class="nav-item" role="presentation">
                <button class="nav-link" id="tab-valores" data-bs-toggle="tab" data-bs-target="#Contabilidad" type="button" role="tab">Contabilidad</button>
            </li>
            <li class="nav-item" role="presentation">
                <button class="nav-link" id="tab-opciones" data-bs-toggle="tab" data-bs-target="#Estados" type="button" role="tab">Estados</button>
            </li>
            <li class="nav-item" role="presentation">
                <button class="nav-link" id="tab-Historia" data-bs-toggle="tab" data-bs-target="#Historia" type="button" role="tab">Historico</button>
            </li>
        </ul>
        <div class="tab-content border p-3 bg-light rounded-bottom shadow-sm" id="filtrosTabsContent">
            <!-- TAB GENERAL -->
            <div class="tab-pane fade show active" id="general" role="tabpanel">
                <div class="row mb-3">
                    <div class="col-md-2">
                        <label>Número de Radicación:</label>
                        <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="form-control" />
                    </div>
                    <div class="col-md-2">
                        <label>No. Identificación:</label>
                        <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="form-control" />
                    </div>
                    <div class="col-md-2">
                        <label>Fecha Inicio Rango:</label>
                        <asp:TextBox ID="txtBusFecIni" runat="server" CssClass="form-control" TextMode="Date" />
                    </div>
                    <div class="col-md-2">
                        <label>Fecha Fin Rango :</label>
                        <asp:TextBox ID="txtBusFecFin" runat="server" CssClass="form-control" TextMode="Date" />
                    </div>
                    <div class="col-md-2">
                        <label>Secuencial Kactus:</label>
                        <asp:TextBox ID="txtBusFecFF" runat="server" CssClass="form-control" />
                    </div>  
                     <div class="col-md-2">
                         <label>Contingencia:</label>
                         <asp:DropDownList ID="txtContingencia" runat="server" CssClass="form-control">
                             <asp:ListItem Text="Seleccione..." Value=""></asp:ListItem>
                              <asp:ListItem Text="General" Value="General" />
                             <asp:ListItem Text="Accidente de tránsito" Value="Accidente de tránsito" />
                             <asp:ListItem Text="Maternidad" Value="Maternidad" />
                             <asp:ListItem Text="Enfermedad profesional" Value="Enfermedad profesional" />
                             <asp:ListItem Text="Paternidad" Value="Paternidad" />
                         </asp:DropDownList>
                     </div>         
                     </div>
            </div>
            <!-- TAB EMPRESA -->
            <div class="tab-pane fade" id="Pagos" role="tabpanel">
                <div class="row mb-3">
                    <div class="col-md-3">
                        <label>RC Husi:</label>
                        <asp:TextBox ID="txtRchusi" runat="server" CssClass="form-control" />
                    </div>   
                           <div class="col-md-2">
                                <label>No. Identificación:</label>
                                <asp:TextBox ID="txtidenti" runat="server" CssClass="form-control" />
                           </div>   
                          <div class="col-md-2">
                                <label>Secuencial Ksctus:</label>
                                <asp:TextBox ID="txtSecua" runat="server" CssClass="form-control" />
                           </div> 
                    <div class="col-md-3">
                        <label>Fecha Pago (Inicio):</label>
                        <asp:TextBox ID="txtBusFecIniRango" runat="server" CssClass="form-control" TextMode="Date" />
                    </div>
                    <div class="col-md-3">
                        <label>Fecha Pago (Fin):</label>
                        <asp:TextBox ID="txtBusFecFFRango" runat="server" CssClass="form-control" TextMode="Date" />
                    </div>
                      <div class="form-row mt-4" style="display: flex; flex-direction: column; align-items: center; gap: 15px;">
                        <div style="display: flex; justify-content: center; flex-wrap: wrap; gap: 15px;">
                            <asp:Label ID="lblValorInc" runat="server" CssClass="SeguFijoLabel" Text="Valor total Cartera: " Visible="true" />
                            <asp:Label ID="lblValor" runat="server" CssClass="SeguFijoLabel" Visible="true" />
                            <asp:Label ID="lblValordD" runat="server" CssClass="SeguFijoLabel" Text="Valor Recibo Caja aplicado: " Visible="true" />
                            <asp:Label ID="lblValord" runat="server" CssClass="SeguFijoLabel" Visible="true" />
                            <asp:Label ID="lblValorAp" runat="server" CssClass="SeguFijoLabel" Text="Valores por aplicar: " Visible="true" />
                            <asp:Label ID="lblValorAprob" runat="server" CssClass="SeguFijoLabel" Visible="true" />     
                        </div>
                    </div>
                </div>
            </div>
            <!-- TAB VALORES -->
            <div class="tab-pane fade" id="Contabilidad" role="tabpanel">
                <div class="row mb-3">
                           <div class="col-md-2">
                               <label>No. Identificación:</label>
                               <asp:TextBox ID="txtBusNumIc" runat="server" CssClass="form-control" />
                           </div>   
                    <div class="col-md-2">
                        <label>Secuancial Ksctus:</label>
                        <asp:TextBox ID="txtSecuanK" runat="server" CssClass="form-control" />
                    </div> 
                      <div class="col-md-2">
                      <label>Contingencia:</label>
                      <asp:DropDownList ID="txtContingenciaC" runat="server" CssClass="form-control">
                          <asp:ListItem Text="Seleccione..." Value=""></asp:ListItem>
                           <asp:ListItem Text="General" Value="General" />
                          <asp:ListItem Text="Accidente de tránsito" Value="Accidente de tránsito" />
                          <asp:ListItem Text="Maternidad" Value="Maternidad" />
                          <asp:ListItem Text="Enfermedad profesional" Value="Enfermedad profesional" />
                          <asp:ListItem Text="Paternidad" Value="Paternidad" />
                      </asp:DropDownList>
                  </div>
                    <div class="col-md-2">
                        <label>Fecha Acumula (Inicio):</label>
                        <asp:TextBox ID="txtBusFecIniRangoA" runat="server" CssClass="form-control" TextMode="Date" />
                    </div>
                    <div class="col-md-2">
                        <label>Fecha Acumula (Fin):</label>
                        <asp:TextBox ID="txtBusFecFFRangoA" runat="server" CssClass="form-control" TextMode="Date" />
                    </div>
                      <div class="form-row mt-4" style="display: flex; flex-direction: column; align-items: center; gap: 15px;">
                        <div style="display: flex; justify-content: center; flex-wrap: wrap; gap: 15px;">
                            <asp:Label ID="lblValorC" runat="server" CssClass="SeguFijoLabel" Text="Valor Contable: " Visible="true" />
                            <asp:Label ID="lblValorCC" runat="server" CssClass="SeguFijoLabel" Visible="true" />
                            <asp:Label ID="lblTotalR" runat="server" CssClass="SeguFijoLabel" Text="Total Registros: " Visible="true" />
                            <asp:Label ID="lblTotalRR" runat="server" CssClass="SeguFijoLabel" Visible="true" />
                            <asp:Label ID="lblValN" runat="server" CssClass="SeguFijoLabel" Text="Valores no contabilizados: " Visible="true" />
                            <asp:Label ID="lblValNN" runat="server" CssClass="SeguFijoLabel" Visible="true" />     
                            <asp:Label ID="lblTotalRN" runat="server" CssClass="SeguFijoLabel" Text="Total Registros no contabilizados: " Visible="true" />
                            <asp:Label ID="lblTotalRNN" runat="server" CssClass="SeguFijoLabel" Visible="true" />
                        </div>
                    </div>
                </div>
                </div>
            <!-- TAB OPCIONES -->
       <div class="tab-pane fade" id="Estados" role="tabpanel">
    <div class="row mb-3">
        <div class="col-md-3">
            <label>Estado Cargue:</label>
            <asp:DropDownList ID="txtEstados" runat="server" CssClass="form-control" 
                              AutoPostBack="True" OnSelectedIndexChanged="txtEstados_SelectedIndexChanged">
                <asp:ListItem Text="Seleccione..." Value=""></asp:ListItem>
                <asp:ListItem Text="Pagada" Value="1"></asp:ListItem>
                <asp:ListItem Text="CXC" Value="2"></asp:ListItem>
                <asp:ListItem Text="Castigada" Value="3"></asp:ListItem>
                <asp:ListItem Text="CXC Parcial" Value="5"></asp:ListItem>
                <asp:ListItem Text="Gasto" Value="4"></asp:ListItem>
                <asp:ListItem Text="DP" Value="6"></asp:ListItem>
            </asp:DropDownList>
        </div>
        <div class="col-md-3">
            <label>Subestado:</label>
            <asp:DropDownList ID="DropDownList1" runat="server" CssClass="form-control">
                <asp:ListItem Text="Seleccione..." Value=""></asp:ListItem>
            </asp:DropDownList>
        </div>
        <div class="col-md-3">
            <label>Fecha pago (Inicio):</label>
            <asp:TextBox ID="txtFecRangoI" runat="server" CssClass="form-control" TextMode="Date" />
        </div>
        <div class="col-md-3">
            <label>Fecha pago (Fin):</label>
            <asp:TextBox ID="txtFecRangoF" runat="server" CssClass="form-control" TextMode="Date" />
        </div>
    </div>
    <div class="row mb-3">
        <div class="col-md-3">
            <asp:CheckBox ID="chkConAnticipo" runat="server" Text="Con Anticipo" CssClass="form-check-input" />
        </div>
    </div>
    <div id="divCXC" runat="server" class="form-row mt-4" 
         style="display: flex; flex-direction: column; align-items: center; gap: 15px;" visible="false">
        <div style="display: flex; justify-content: center; flex-wrap: wrap; gap: 15px;">
            <asp:Label ID="lblCxcc" runat="server" CssClass="SeguFijoLabel" Text="CXC:" />
            <asp:Label ID="lblCXC" runat="server" CssClass="SeguFijoLabel" />
<asp:Label ID="lblCastigadoD" runat="server" CssClass="SeguFijoLabel" Text="CASTIGADO:" Visible="false" />
        <asp:Label ID="lblCastigadoDD" runat="server" CssClass="SeguFijoLabel" Visible="false" />
            <asp:Label ID="lblValPagaD" runat="server" CssClass="SeguFijoLabel" Text="PAGADO:" />
            <asp:Label ID="lblValPagaDD" runat="server" CssClass="SeguFijoLabel" />
            <asp:Label ID="lblTCXC" runat="server" CssClass="SeguFijoLabel" Text="Total Registros:" />
            <asp:Label ID="lblTTcxc" runat="server" CssClass="SeguFijoLabel" />
            <asp:Label ID="lblSum" runat="server" CssClass="SeguFijoLabel" Text="Valor contable:" />
            <asp:Label ID="lblSumc" runat="server" CssClass="SeguFijoLabel" />
        </div>
    </div>
</div>
              <!-- TAB Historial -->
                        <div class="tab-pane fade" id="Historia" role="tabpanel">
                        <div class="row mb-3">
                            <div class="col-md-3">
                                <label>Estado Cargue:</label>
                                <asp:DropDownList ID="ddlEstado" runat="server" CssClass="form-control" AutoPostBack="True">
                                    <asp:ListItem Text="Seleccione..." Value=""></asp:ListItem>
                                    <asp:ListItem Text="Pagada" Value="1"></asp:ListItem>
                                    <asp:ListItem Text="CXC" Value="2"></asp:ListItem>
                                    <asp:ListItem Text="Castigada" Value="3"></asp:ListItem>
                                    <asp:ListItem Text="CXC Parcial" Value="5"></asp:ListItem>
                                    <asp:ListItem Text="DP" Value="6"></asp:ListItem>
                                </asp:DropDownList>
                            </div>
                            <div class="col-md-3">
                                <label>Informe:</label>
                                <asp:DropDownList ID="ddlInforme" runat="server" CssClass="form-control">
                                    <asp:ListItem Text="Seleccione..." Value=""></asp:ListItem>
                                </asp:DropDownList>
                            </div>
                            <div class="col-md-2">
                                <label>No. Identificación:</label>
                                <asp:TextBox ID="txtidentiH" runat="server" CssClass="form-control" />
                            </div>
                            <div class="col-md-2">
                                <label>Secuencial Ksctus:</label>
                                <asp:TextBox ID="txtSecuaH" runat="server" CssClass="form-control" />
                            </div>
                            <div class="col-md-3">
                                <label>Fecha pago (Inicio):</label>
                                <asp:TextBox ID="txtFecI" runat="server" CssClass="form-control" TextMode="Date" />
                            </div>
                            <div class="col-md-3">
                                <label>Fecha pago (Fin):</label>
                                <asp:TextBox ID="txtFecF" runat="server" CssClass="form-control" TextMode="Date" />
                            </div>
                        </div>
                    <!-- Resumen -->
                        <div id="div1" runat="server" class="form-row mt-4"
                             style="display: flex; flex-direction: column; align-items: center; gap: 15px;">
                            <div style="display: flex; justify-content: center; flex-wrap: wrap; gap: 15px;">

                                <asp:Label ID="lblCXCCH" runat="server" CssClass="SeguFijoLabel" Text="CXC:" Visible="false" />
                                <asp:Label ID="lblCXTCH" runat="server" CssClass="SeguFijoLabel" Visible="false" />

                                <asp:Label ID="lblPagadoH" runat="server" CssClass="SeguFijoLabel" Text="Pagado:" Visible="false" />
                                <asp:Label ID="lblPagadoTH" runat="server" CssClass="SeguFijoLabel" Visible="false" />

                                <asp:Label ID="lblTotalHR" runat="server" CssClass="SeguFijoLabel" Text="Total Registros:" Visible="false" />
                                <asp:Label ID="lblTotalHRR" runat="server" CssClass="SeguFijoLabel" Visible="false" />

                                <asp:Label ID="lblaValorTH" runat="server" CssClass="SeguFijoLabel" Text="Valor contable:" Visible="false" />
                                <asp:Label ID="lblaValorTTH" runat="server" CssClass="SeguFijoLabel" Visible="false" />

                                <asp:Label ID="lblMayores" runat="server" CssClass="SeguFijoLabel" Text="Mayores Valores:" Visible="false" />
                                 <asp:Label ID="lblMayoresM" runat="server" CssClass="SeguFijoLabel" Visible="false" />

                                  <asp:Label ID="lblMenores" runat="server" CssClass="SeguFijoLabel" Text="Menores Valores:" Visible="false" />
                             <asp:Label ID="lblMenoresM" runat="server" CssClass="SeguFijoLabel" Visible="false" />

                            </div>
                        </div>
                     </div>
                            <div class="d-flex justify-content-center gap-3 mt-3">
                                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="btn btn-primary px-4" />
                                <asp:Button ID="btnLimpiar" runat="server" Text="Limpiar" CssClass="btn btn-secondary px-4" />
                            </div>
                          </div>
                       </div>
                        <!-- Labels de resultados -->
                </asp:Panel>
            <table style="width:90%; margin-top:10px; margin-left:auto; margin-right:auto;">
                    <tr>
                        <td colspan="6">
                            <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="20px" Visible="false" />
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
                </table>
                <!-- GridView de resultados -->
                <div class="mt-4 text-center">
                    <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CssClass="Grilla"
                        CellPadding="4" ForeColor="#333" GridLines="None" PageSize="14" AllowPaging="True" AllowSorting="True"
                        OnPageIndexChanging="grdConfi_PageIndexChanging"
                        DataKeyNames="SECUENCIAL_KACTUS,NO_RADICACION"  style="width:80%; margin:auto;">
                        <Columns>
                            <asp:BoundField DataField="NO_RADICACION" HeaderText="Número radicación" />
                            <asp:BoundField DataField="SECUENCIAL_KACTUS" HeaderText="Sec Kactus" />
                            <asp:BoundField DataField="NO_IDENTIFICACION" HeaderText="Identificación" />
                            <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="Inicio" DataFormatString="{0:dd/MM/yyyy}" />
                            <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="Fin" DataFormatString="{0:dd/MM/yyyy}" />
                            <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="Días Incap" />
                            <asp:BoundField DataField="CANTIDAD" HeaderText="Días Contab"/>
                            <asp:BoundField DataField="FECHA_PAGO_CONTABILIZACIÓN" HeaderText="Fecha Pago"  DataFormatString="{0:dd/MM/yyyy}" />
                            <asp:BoundField DataField="ESTADO_FINAL_PROCESO" HeaderText="Estado" />
                            <asp:BoundField DataField="RC_HUSI" HeaderText="RC Husi" />
                            <asp:BoundField DataField="VALOR_CONTABILIDAD" HeaderText="Valor Contable" />
                            <asp:BoundField DataField="FECHA_ACUMULA" HeaderText="Fecha Contable" DataFormatString="{0:dd/MM/yyyy}"  />
                      <asp:TemplateField HeaderText="Valor Aprobado">
                <ItemTemplate>
                    <%# If(Eval("VALOR_APROBADO") Is Nothing OrElse Eval("VALOR_APROBADO") Is DBNull.Value, "",
                                                If(Eval("VALOR_APROBADO").ToString().Contains("."), Eval("VALOR_APROBADO").ToString().Split("."c)(0), Eval("VALOR_APROBADO").ToString())) %>
                </ItemTemplate>
                <ItemStyle />
            </asp:TemplateField>
                <asp:TemplateField HeaderText="Seleccionar">
                <ItemTemplate>
                    <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server"
                        AlternateText="Seleccionar"
                        ImageAlign="Middle"
                        CssClass="imagenGrilla"
                        ImageUrl="~/Imagenes/seleccionar.png"
                        ToolTip="Seleccionar"
                        Height="15px"
                        OnClick="imgbttDetalleSeleccion_Click" />
                </ItemTemplate>
                <HeaderStyle HorizontalAlign="Center" />
                <ItemStyle HorizontalAlign="Center" />
            </asp:TemplateField>
            </Columns>
        </asp:GridView>
    </div>
     </td>
        </tr>
    </table>        
   <div style="display: flex; justify-content: center; gap: 20px; margin-top: 20px;">
    <asp:Button 
        ID="btnExportarExcel" 
        runat="server" 
        Text="⬇ Descargar Excel" 
        OnClick="btnExportarExcel_Click"
        CssClass="btn-exportar"
        Visible="false" />
    <asp:Button 
        ID="btnExportarPdf" 
        runat="server" 
        Text="⬇ Descargar Reporte" 
        OnClick="btnExportarPdf_Click"
        CssClass="btn-exportar"
        Visible="false" />
</div>

        <!-- Campo oculto para saber qué tab está activo -->
    <input type="hidden" id="activeTab" name="activeTab" value="general" />
    <!-- Script para actualizar el tab activo -->
    <script>
        document.addEventListener("DOMContentLoaded", function () {
            const hiddenInput = document.getElementById("activeTab");
            const tabLinks = document.querySelectorAll('[data-bs-toggle="tab"]');
            const tabContainer = document.getElementById("filtrosTabs");


            const lastTab = sessionStorage.getItem("activeTab");
            if (lastTab) {
                const tabButton = tabContainer.querySelector(`[data-bs-target="#${lastTab}"]`);
                if (tabButton) {
                    const tab = new bootstrap.Tab(tabButton);
                    tab.show();
                    hiddenInput.value = lastTab;
                }
            }
            tabLinks.forEach(tab => {
                tab.addEventListener("shown.bs.tab", function (e) {
                    const activeTabId = e.target.getAttribute("data-bs-target").replace("#", "");
                    hiddenInput.value = activeTabId;
                    sessionStorage.setItem("activeTab", activeTabId);
                });
            });
        });
    </script>
</asp:Content>
