<%@ Page Language="vb" Async="true" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ProcesoDriveQuala.aspx.vb" Inherits="Ffincap.ProcesoDriveQuala" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>
<style type="text/css">

.Grilla { width: 90%; table-layout: fixed; border-collapse: collapse; white-space: normal; }
.Grilla td, .Grilla th { padding: 2px 1px; font-size: 12px; word-wrap: break-word; overflow-wrap: break-word; white-space: normal; }
.editable { min-width: 100px; padding: 4px; border: 1px dashed #ccc; background-color: #f9f9f9; cursor: text; font-size: 12px; box-sizing: border-box; }
.editable:focus { outline: 2px solid #0078d4; background-color: #fff; border-color: #00cc66; box-shadow: 0 0 5px rgba(0,204,102,0.3); }
.botones-contenedor { display: flex; justify-content: center; gap: 20px; flex-wrap: wrap; padding: 20px 0; }
.btn-accion { background-color: #007bff; border: none; color: white; padding: 12px 20px; font-size: 14px; border-radius: 8px; cursor: pointer; transition: background-color 0.3s ease; min-width: 180px; text-align:center; display: block; margin: 0 auto; }
.btn-accion:hover { background-color: #0056b3; }
#modalEditar { display: none !important; position: fixed; z-index: 99999; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.6); justify-content: center; align-items: center; padding: 20px; overflow-y: auto; }
#modalEditar.show { display: flex !important; }
#resultadoModal { display: none !important; position: fixed; z-index: 99999; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.6); justify-content: center; align-items: center; padding: 20px; overflow-y: auto; }
#resultadoModal.show { display: flex !important; }
.modal-content { background: #ffffff; padding: 30px 40px; border-radius: 16px; width: 50%; max-width:900px; max-height: 90vh; overflow-y: auto; box-shadow: 0 12px 30px rgba(0,0,0,0.25); animation: fadeIn 0.35s ease; position: relative; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; z-index: 100000; }
.close { position: absolute; top: 15px; right: 20px; font-size: 28px; font-weight: bold; color: #555; cursor: pointer; transition: color 0.2s; z-index: 100001; }
.close:hover { color: #00cc66; }
@keyframes fadeIn { from { opacity: 0; transform: scale(0.95); } to { opacity: 1; transform: scale(1); } }
.modal-content h3 { margin-top: 0; margin-bottom: 25px; font-size: 22px; color: #00467f; text-align: center; }
.modal-table { width: 100%; border-collapse: collapse; }
.modal-table tr { display: grid; grid-template-columns: 1fr 1fr 1fr 1fr; gap: 15px; margin-bottom: 12px; }
.modal-table td { display: flex; flex-direction: column; padding: 0; }
.modal-table label { font-weight: 600; color: #333; font-size: 11px; margin-bottom: 4px; }
.modal-table .editable { width: 100%; padding: 7px 10px; border: 1px solid #ccc; border-radius: 6px; font-size: 12px; box-sizing: border-box; }
.modal-table .editable:focus { outline: 2px solid #0078d4; border-color: #0078d4; background-color: #fff; }
.modal .btn-accion { display: block; margin: 20px auto 0; width: 200px; }
@media (max-width: 1200px) { .modal-table tr { grid-template-columns: 1fr 1fr 1fr; } }
@media (max-width: 900px)  { .modal-table tr { grid-template-columns: 1fr 1fr; } }
@media (max-width: 768px) { .modal-content { padding: 20px; max-width: 95%; } .modal-table tr { grid-template-columns: 1fr; } }
</style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <asp:ScriptManager ID="ScriptManager1" runat="server" AsyncPostBackTimeout="900" />


<asp:UpdatePanel ID="UpdatePanelProceso" runat="server" UpdateMode="Conditional">
        <ContentTemplate>

            <asp:Timer ID="tmrProgreso" runat="server" Interval="4000" Enabled="false" OnTick="tmrProgreso_Tick" />

            <div class="SegundaCajaOpaca" style="width: 750px; margin: 0 auto;">
                <div class="fila-completa" id="titulo-caja">
                    <h2 class="titulo-form">&nbsp;GESTIONAR LAS INCAPACIDADES (QUALA) </h2>
                </div>
               <table id="tblExcepcion" runat="server" width="100%">
                    <tr>
                        <td class="primeraColumna" width="20%">
                            <asp:Label ID="lblFecDesde" runat="server" Text="Fecha desde: *" CssClass="SeguFijoLabel" />
                        </td>
                        <td width="30%">
                            <asp:TextBox ID="txtFecDesde" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="95%" />
                        </td>
                        <td class="primeraColumna" width="15%">
                            <asp:Label ID="lblFecHasta" runat="server" Text="Fecha hasta: *" CssClass="SeguFijoLabel" />
                        </td>
                        <td width="30%">
                            <asp:TextBox ID="txtFecHasta" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="95%" />
                        </td>
                        <td class="primeraColumna" width="15%" style="text-align: center; vertical-align: middle;">
                            <asp:Button ID="btnDescargarBD" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" />
                        </td>
                    </tr>
                    <tr>
                        <td class="primeraColumna" width="40%"></td>
                        <td width="15%">
                            <asp:Label Id="errorFecInicia" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                        </td>
                    </tr>
                    <tr>
                        <td><asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false"/></td>
                        <td><asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false"/></td>
                    </tr>
                    <tr>
                        <td><asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" /></td>
                        <td><asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" /></td>
                    </tr>
                    <tr>
                        <td><asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" /></td>
                        <td><asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" /></td>
                    </tr>
                </table>
            </div>
            <br /><br />

            <div style="text-align: center;">
                <div class="scroll-container">
                    <asp:GridView ID="GridView1" runat="server"
                        AutoGenerateColumns="False" CssClass="Grilla" PageSize="20" AllowPaging="True"
                        OnPageIndexChanging="GridView1_PageIndexChanging" GridLines="None" ShowFooter="True"
                        DataKeyNames="ESTADO_CARGA,NO_RADICACION,NIT,NUMERO_IDENTIFICACION,ID,FECHA_INICIO_INCAPACIDAD,DIAS_INCAPACIDAD,DIAGNOSTICO">
                        <Columns>
                            <asp:TemplateField HeaderText="Estado" HeaderStyle-Width ="110px" ItemStyle-Width="110px">
                                <ItemTemplate><%# Eval("ESTADO_CARGA") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtESTADOCARGAFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="No Radicacion" HeaderStyle-Width ="65px" ItemStyle-Width="65px">
                                <ItemTemplate><%# Eval("NO_RADICACION") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtNUMRADICACIONWEBFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Nit" HeaderStyle-Width ="65px" ItemStyle-Width="65px">
                                <ItemTemplate><%# Eval("NIT") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtNITFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Numero Identificacion" HeaderStyle-Width ="80px" ItemStyle-Width="80px">
                                <ItemTemplate><%# Eval("NUMERO_IDENTIFICACION") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtNumeroIdentificacionFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Fec Sist" HeaderStyle-Width ="70px" ItemStyle-Width="70px">
                                <ItemTemplate><%# Eval("FECRECEMP", "{0:yyyy-MM-dd}") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtFechaRecepFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Fec Inicio" HeaderStyle-Width ="70px" ItemStyle-Width="70px">
                                <ItemTemplate><%# Eval("FECHA_INICIO_INCAPACIDAD", "{0:yyyy-MM-dd}") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtFechaIniFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Fec Fin" HeaderStyle-Width ="70px" ItemStyle-Width="70px">
                                <ItemTemplate><%# Eval("FECHA_FIN_INCAPACIDAD", "{0:yyyy-MM-dd}") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtFechaFinFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Dias" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                                <ItemTemplate><%# Eval("DIAS_INCAPACIDAD") %></ItemTemplate>
                                <FooterTemplate><asp:TextBox ID="txtDiasIncapFooter" runat="server" CssClass="editable" /></FooterTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Pdf" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="UnirYDescargarPdfs" runat="server" ImageUrl="~/Imagenes/seleccionar.png" Height="15px" CommandName="UnirPDF" CommandArgument='<%# Eval("NO_RADICACION") & "|" & Eval("NUMERO_IDENTIFICACION") %>' />
                                </ItemTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Edit" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="btnEditarRegistro" runat="server" ImageUrl="~/Imagenes/editar.png" Width="18px" ToolTip="Editar" CommandName="EditarRegistro" CommandArgument='<%# Eval("NO_RADICACION") & "|" & Eval("NUMERO_IDENTIFICACION") %>' />
                                </ItemTemplate>
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="IBC" HeaderStyle-Width="50px" ItemStyle-Width="50px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttCalcularIBC" runat="server" 
                                        ImageUrl="~/Imagenes/dinero.png" 
                                        ToolTip="Calcular valorización IBC" 
                                        Height="18px"
                                        CommandName="CalcularIBC"
                                        CommandArgument='<%# Eval("NO_RADICACION") & "|" & Eval("NUMERO_IDENTIFICACION") & "|" & Eval("NIT") %>' />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Crear empleado" HeaderStyle-Width="65px" ItemStyle-Width="65px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttCrearUsuario" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCrearUsuario_Click"  />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Corregir ausencia" HeaderStyle-Width="65px" ItemStyle-Width="65px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttCrearAusencia" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCrearAusencia_Click"  />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Valida posible existe" HeaderStyle-Width ="65px" ItemStyle-Width="65px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttValidaPosibleExiste" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttValidaPosibleExiste_Click"  />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Corregir fechas" HeaderStyle-Width="65px" ItemStyle-Width="65px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttCrearFechas" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCrearFechas_Click"  />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="Corregir diagnóstico" HeaderStyle-Width ="65px" ItemStyle-Width="65px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttCrearDiagnostico" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCrearDiagnostico_Click"  />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>

                       <asp:TemplateField HeaderText="Enviar Correo" HeaderStyle-Width="65px" ItemStyle-Width="65px">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttEnviarCorreo" runat="server" AlternateText="Enviar Correo" ImageAlign="Middle" CssClass="imagenGrilla"
                                        ImageUrl="~/Imagenes/correoP.png" ToolTip="Enviar Correo" Height="18px" OnClick = "imgbttEnviarCorreo_Click"  />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center"/>
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>
                            <asp:TemplateField HeaderText="" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                                <HeaderTemplate>
                                    <asp:CheckBox ID="chkSeleccionarTodos" runat="server" onclick="seleccionarTodos(this)" />
                                </HeaderTemplate>
                                <ItemTemplate>
                                    <asp:CheckBox ID="chkSeleccionar" runat="server" />
                                </ItemTemplate>
                            </asp:TemplateField>
                        </Columns>
                        <FooterStyle CssClass="footer" />
                        <HeaderStyle HorizontalAlign="Center" />
                        <PagerStyle CssClass="pgr" HorizontalAlign="Center" />
                        <RowStyle HorizontalAlign="Left" />
                    </asp:GridView>
                </div>
            </div>

            <div class="botones-contenedor">
                <asp:Button ID="btnCargar" runat="server" Text="Cargar Incapacidades" CssClass="btn-accion" OnClick="btnCargar_Click" Visible="false" />
                <asp:Button ID="btnAzure" runat="server" Text="Cargar Azure" CssClass="btn-accion" OnClick="btnAzure_Click" Visible="false" />
                <asp:Button ID="btnDescargarPdfs" runat="server" Text="Descargar Carpeta" CssClass="btn-accion" OnClick="btnDescargarPdfs_Click" Visible="false" />
                <asp:Button ID="imgbttActualizar_Click" runat="server" Text="Actualizar" CssClass="btn-accion" OnClick="btnActualizar_Click" Visible="false" />
                <asp:Button ID="btnEliminar" runat="server" Text="Eliminar Seleccionados" CssClass="btn-accion" OnClick="btnEliminar_Click" Visible="false" OnClientClick="return confirm('¿Está seguro de eliminar los registros seleccionados?');" />
            </div>
            <asp:Label ID="lblMensaje" runat="server" ForeColor="Red" />


            <div id="modalEditar" runat="server" ClientIDMode="Static">
                <div class="modal-content">
                    <span class="close" onclick="document.getElementById('modalEditar').classList.remove('show');">&times;</span>
                    <h3>Editar Registro</h3>
                    <asp:HiddenField ID="hfNoRadicacion" runat="server" />
                    <asp:HiddenField ID="hfNumeroIdent" runat="server" />
                    <table class="modal-table">
                        <tr>
                            <td><label>No radicacion:</label></td>
                            <td><asp:TextBox ID="txtNO_RADICACION" runat="server" CssClass="editable" /></td>
                            <td><label>Identificacion:</label></td>
                            <td><asp:TextBox ID="txtIDENTIFICACION" runat="server" CssClass="editable" /></td>
                        </tr>
                        <tr>
                            <td><label>Nit:</label></td>
                            <td><asp:TextBox ID="txtModalNIT" runat="server" CssClass="editable" /></td>
                            <td><label>Observación:</label></td>
                            <td><asp:TextBox ID="txtModalOBSERV" runat="server" CssClass="editable" /></td>
                        </tr>
                        <tr>
                            <td><label>Fecha Inicio:</label></td>
                            <td><asp:TextBox ID="txtModalFechaIni" runat="server" CssClass="editable" TextMode="Date" /></td>
                            <td><label>Fecha Fin:</label></td>
                            <td><asp:TextBox ID="txtModalFechaFin" runat="server" CssClass="editable" TextMode="Date" /></td>
                        </tr>
                        <tr>
                            <td><label>Días incapacidad:</label></td>
                            <td><asp:TextBox ID="txtModalDias" runat="server" CssClass="editable" /></td>
                            <td><label>Diagnóstico:</label></td>
                            <td><asp:TextBox ID="txtModalDiagnostico" runat="server" CssClass="editable" /></td>
                        </tr>
                        <tr>
                            <td><label>Fecha recepcion:</label></td>
                            <td><asp:TextBox ID="txtFECHA_RECEPCION" runat="server" CssClass="editable" TextMode="Date"/></td>
                            <td><label>Origen Enfermedad:</label></td>
                            <td><asp:TextBox ID="txtORIGEN_ENFERMEDAD" runat="server" CssClass="editable" /></td>
                        </tr>
                        <tr>
                            <td><label>Tipo contingencia:</label></td>
                            <td><asp:TextBox ID="txtTIPO_CONTINGENCIA" runat="server" CssClass="editable" /></td>
                            <td><label>Tipo Atencion:</label></td>
                            <td><asp:TextBox ID="txtTIPO_ATENCION" runat="server" CssClass="editable" /></td>
                        </tr>
                        <tr>
                            <td><label>Tramite:</label></td>
                            <td><asp:TextBox ID="txtTRAMITE" runat="server" CssClass="editable" /></td>
                            <td><label>Fecha Causacion:</label></td>
                            <td><asp:TextBox ID="txtFECCAU" runat="server" CssClass="editable" TextMode="Date"/></td>
                        </tr>
                        <tr>
                            <td><label>R. M. médico:</label></td>
                            <td><asp:TextBox ID="txtrmMedico" runat="server" CssClass="editable" /></td>
                        </tr>
                    </table>
                    <asp:Button ID="btnActualizarModal" runat="server" Text="Actualizar" CssClass="btn-accion" OnClick="btnActualizarModal_Click" />
                </div>
            </div>

<div id="modalIBC" runat="server" ClientIDMode="Static" style="display:none; position:fixed; z-index:99999; top:0; left:0; width:100%; height:100%; background:rgba(0,0,0,0.6); justify-content:center; align-items:center; padding:20px; overflow-y:auto;">
    <div class="modal-content" style="max-width:650px;">
        <span class="close" onclick="document.getElementById('modalIBC').style.display='none';">&times;</span>
        <h3>Valorización IBC</h3>

        <asp:HiddenField ID="hfIBCNoRad" runat="server" />
        <asp:HiddenField ID="hfIBCNumIdent" runat="server" />
        <asp:HiddenField ID="hfIBCNit" runat="server" />

        <table class="modal-table" style="display:block;">
            <tr style="display:grid; grid-template-columns: 1fr 1fr; gap:15px;">
                <td><label>Identificación:</label>
                    <asp:Label ID="lblIBCIdent" runat="server" Font-Bold="true" /></td>
                <td><label>IBC Empleado:</label>
                    <asp:Label ID="lblIBCValor" runat="server" Font-Bold="true" /></td>
            </tr>
            <tr style="display:grid; grid-template-columns: 1fr 1fr; gap:15px;">
                <td><label>Valor día:</label>
                    <asp:Label ID="lblIBCValorDia" runat="server" Font-Bold="true" /></td>
                <td><label>Días incapacidad:</label>
                    <asp:Label ID="lblIBCDias" runat="server" Font-Bold="true" /></td>
            </tr>
            <tr style="display:grid; grid-template-columns: 1fr 1fr; gap:15px;">
                <td><label>Días a pagar (post-prorroga/deducción):</label>
                    <asp:Label ID="lblIBCDiasPago" runat="server" Font-Bold="true" /></td>
                <td><label>Tipo contingencia:</label>
                    <asp:Label ID="lblIBCTipoCont" runat="server" Font-Bold="true" /></td>
            </tr>
            <tr style="display:grid; grid-template-columns: 1fr 1fr; gap:15px;">
                <td><label>% Aplicado:</label>
                    <asp:Label ID="lblIBCPorcentaje" runat="server" Font-Bold="true" /></td>
                <td><label>Es prórroga:</label>
                    <asp:Label ID="lblIBCEsProrroga" runat="server" Font-Bold="true" /></td>
            </tr>
            <tr style="display:block;">
                <td><label>Observación / Fórmula aplicada:</label>
                    <asp:Label ID="lblIBCObservacion" runat="server" ForeColor="#555" Font-Size="Small" /></td>
            </tr>
            <tr style="display:block; margin-top:10px;">
                <td><label>Valor calculado (editable):</label>
                    <asp:TextBox ID="txtIBCValorCalc" runat="server" CssClass="editable" Width="100%" Font-Size="16px" Font-Bold="true" />
                </td>
            </tr>
        </table>

        <asp:Button ID="btnAceptarIBC" runat="server" Text="Aceptar y Guardar" 
            CssClass="btn-accion" OnClick="btnAceptarIBC_Click" 
            style="margin-top:20px;" />
    </div>
</div>
            
        
               </ContentTemplate>
        <Triggers>
            <asp:AsyncPostBackTrigger ControlID="btnDescargarBD" EventName="Click" />
            <asp:PostBackTrigger ControlID="btnDescargarPdfs" />
        </Triggers>
    </asp:UpdatePanel>

    <!-- CAMBIO AQUÍ: AssociatedUpdatePanelID="UpdatePanelProceso" -->
    <asp:UpdateProgress ID="UpdateProgress1" runat="server" AssociatedUpdatePanelID="UpdatePanelProceso" DisplayAfter="100">
        <ProgressTemplate>
            <div style="position: fixed; top: 0; left: 0; width: 100%; height: 100%; background: rgba(255,255,255,0.85); z-index: 99999; display: flex; flex-direction: column; justify-content: center; align-items: center;">
                <img src="https://i.gifer.com/ZZ5H.gif" alt="Cargando..." style="width: 60px; height: 60px;" />
                <h3 style="color: #00467f; margin-top: 15px; font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;">Procesando correos y PDFs...</h3>
                <p style="font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif; color: #555;">Por favor espere, esto puede tardar unos minutos.</p>
            </div>
        </ProgressTemplate>
    </asp:UpdateProgress>

    <div id="resultadoModal" ClientIDMode="Static">
        <div class="modal-content">
            <span class="close" onclick="document.getElementById('resultadoModal').classList.remove('show');">&times;</span>
            <pre id="modalMensaje"></pre>
        </div>
    </div>
    
    <!-- MODAL ENVIAR CORREO -->
    <div id="modalCorreo" ClientIDMode="Static" style="display:none; position: fixed; z-index: 99999; top: 0; left: 0; width: 100%; height: 100%; background: rgba(0,0,0,0.6); justify-content: center; align-items: center; padding: 20px; overflow-y: auto;">
        <div class="modal-content">
            <span class="close" onclick="document.getElementById('modalCorreo').style.display='none';">&times;</span>
            <h3>Enviar Correo al Colaborador</h3>
            <asp:HiddenField ID="hfCorreoNoRadicacion" runat="server" />
            <asp:HiddenField ID="hfCorreoNumIdent" runat="server" />
            
            <div style="margin-bottom: 20px;">
                <label style="font-weight: bold;">Seleccione el tipo de correo a enviar:</label><br /><br />
                <asp:DropDownList ID="ddlTipoCorreo" runat="server" CssClass="textBoxDatosIngreso" style="width: 100%; padding: 8px; font-size: 14px;" onchange="mostrarChecklist(this.value)">
                    <asp:ListItem Text="-- Seleccione una opción --" Value="" />
                    <asp:ListItem Text="1. La incapacidad cumple con los requisitos" Value="1" />
                    <asp:ListItem Text="2. La incapacidad no cumple con los requisitos" Value="2" />
                    <asp:ListItem Text="3. Incapacidad no cumple Decreto 1427" Value="3" />
                </asp:DropDownList>
            </div>

            <!-- Checklist de documentos pendientes (oculto por defecto) -->
            <div id="divChecklist" style="display: none; margin-bottom: 20px; border: 1px solid #ccc; padding: 15px; border-radius: 8px; background-color: #f9f9f9;">
                <label style="font-weight: bold; margin-bottom: 10px; display: block;">Seleccione los documentos pendientes:</label>
                <asp:CheckBoxList ID="chkListDocumentos" runat="server" CssClass="checklist-correo">
                    <asp:ListItem Text="Certificado de incapacidad LEGIBLE" Value="Certificado de incapacidad LEGIBLE" />
                    <asp:ListItem Text="Certificado de incapacidad. El documento remitido es Historia clínica" Value="Certificado de incapacidad. El documento remitido es Historia clínica" />
                    <asp:ListItem Text="Soporte resumen de la atención (Historia clínica). Conforme al Decreto 1427 de 2022. IPS no adscrita (atención por fuera de la red)" Value="Soporte resumen de la atención (Historia clínica). Conforme al Decreto 1427 de 2022. IPS no adscrita (atención por fuera de la red)" />
                    <asp:ListItem Text="Copia del FURIPS" Value="Copia del FURIPS" />
                    <asp:ListItem Text="Registro civil de nacimiento del menor" Value="Registro civil de nacimiento del menor" />
                    <asp:ListItem Text="Resumen de atención que indique las semanas de gestación" Value="Resumen de atención que indique las semanas de gestación" />
                    <asp:ListItem Text="Copia cédula de ciudadanía del trabajador" Value="Copia cédula de ciudadanía del trabajador" />
                </asp:CheckBoxList>
            </div>

            <asp:Button ID="btnEnviarCorreoConfirmar" runat="server" Text="Enviar Correo" CssClass="btn-accion" OnClick="btnEnviarCorreoConfirmar_Click" />
        </div>
    </div>
   <script type="text/javascript">
       function mostrarChecklist(valor) {
           var div = document.getElementById('divChecklist');
           if (valor === '2') {
               div.style.display = 'block';
           } else {
               div.style.display = 'none';
           }
       }

       function guardarValor(cell) { console.log("Nuevo valor:", cell.innerText); }
       function seleccionarTodos(chk) {
           var grid = chk.closest("table");
           var inputs = grid.getElementsByTagName("input");
           for (var i = 0; i < inputs.length; i++) {
               if (inputs[i].type === "checkbox" && inputs[i] !== chk) {
                   inputs[i].checked = chk.checked;
               }
           }
       }
       function mostrarModal(mensaje) {
           var modal = document.getElementById("resultadoModal");
           document.getElementById("modalMensaje").textContent = mensaje;
           modal.classList.add("show");
       }
       document.addEventListener("DOMContentLoaded", function () {
           var cerrarModal = document.getElementById("cerrarModal");
           var cerrarModalEditar = document.getElementById("cerrarModalEditar");
           var modalEditar = document.getElementById("modalEditar");
           var resultadoModal = document.getElementById("resultadoModal");
           if (cerrarModal) cerrarModal.addEventListener("click", function () { resultadoModal.classList.remove("show"); });
           if (cerrarModalEditar) cerrarModalEditar.addEventListener("click", function () { modalEditar.classList.remove("show"); });
           window.addEventListener("click", function (event) {
               if (event.target === resultadoModal) resultadoModal.classList.remove("show");
               if (event.target === modalEditar) modalEditar.classList.remove("show");
           });
       });
   </script>
</asp:Content>