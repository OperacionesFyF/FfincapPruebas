<%@ Page Language="vb"  Async="true"  AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="GestionarFormWeb.aspx.vb" Inherits="Ffincap.GestionarFormWeb" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>
<style type="text/css">
 .Grilla {
     width: 75%;
     table-layout: fixed;
     border-collapse: collapse;
     white-space: nowrap;
 }
    .Grilla td, .Grilla th {
        padding: 2px 1px;   
        font-size: 12px;
    }
    .editable {
        min-width: 100px;
        padding: 4px;
        border: 1px dashed #ccc;
        background-color: #f9f9f9;
        cursor: text;
        font-size: 12px;
        box-sizing: border-box;
    }
    .editable:focus {
        outline: 2px solid #0078d4;
        background-color: #fff;
        border-color: #00cc66;
        box-shadow: 0 0 5px rgba(0,204,102,0.3);
    }
    .botones-contenedor {
        display: flex;
        justify-content: center;
        gap: 20px;
        flex-wrap: wrap;
        padding: 20px 0;
    }
    .btn-accion {
        background-color: #007bff; 
        border: none;
        color: white;
        padding: 12px 20px;
        font-size: 14px;
        border-radius: 8px;
        cursor: pointer;
        transition: background-color 0.3s ease;
        min-width: 180px;
        text-align:center;
        display: block;
    margin: 0 auto;
    }
    .btn-accion:hover {
        background-color: #0056b3;
    }   
    /* MODAL STYLES - ESPECÍFICO PARA ESTE FORMULARIO */
    #modalEditar {
        display: none !important;
        position: fixed;
        z-index: 99999;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background: rgba(0,0,0,0.6);
        justify-content: center;
        align-items: center;
        padding: 20px;
        overflow-y: auto;
    }
    #modalEditar.show {
        display: flex !important;
    }
    #resultadoModal {
        display: none !important;
        position: fixed;
        z-index: 99999;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background: rgba(0,0,0,0.6);
        justify-content: center;
        align-items: center;
        padding: 20px;
        overflow-y: auto;
    }
    #resultadoModal.show {
        display: flex !important;
    }
    .modal-content {
        background: #ffffff;
        padding: 30px 40px;
        border-radius: 16px;
        width: 50%;
        max-width:900px;
        max-height: 90vh;
        overflow-y: auto;
        box-shadow: 0 12px 30px rgba(0,0,0,0.25);
        animation: fadeIn 0.35s ease;
        position: relative;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        z-index: 100000;
    }
    .close {
        position: absolute;
        top: 15px;
        right: 20px;
        font-size: 28px;
        font-weight: bold;
        color: #555;
        cursor: pointer;
        transition: color 0.2s;
        z-index: 100001;
    }
    .close:hover {
        color: #00cc66;
    }
    @keyframes fadeIn {
        from {
            opacity: 0;
            transform: scale(0.95);
        }
        to {
            opacity: 1;
            transform: scale(1);
        }
    }
    .modal-content h3 {
        margin-top: 0;
        margin-bottom: 25px;
        font-size: 22px;
        color: #00467f;
        text-align: center;
    }
    .modal-table {
        width: 100%;
        border-collapse: collapse;
    }
    .modal-table tr {
        display: grid;
        grid-template-columns: 1fr 1fr 1fr 1fr;
        gap: 15px;
        margin-bottom: 12px;
    }
    .modal-table td {
        display: flex;
        flex-direction: column;
        padding: 0;
    }
    .modal-table label {
        font-weight: 600;
        color: #333;
        font-size: 11px;
        margin-bottom: 4px;
    }
    .modal-table .editable {
        width: 100%;
        padding: 7px 10px;
        border: 1px solid #ccc;
        border-radius: 6px;
        font-size: 12px;
        box-sizing: border-box;
    }
    .modal-table .editable:focus {
        outline: 2px solid #0078d4;
        border-color: #0078d4;
        background-color: #fff;
    }
    .modal .btn-accion {
        display: block;
        margin: 20px auto 0;
        width: 200px;
    }
    /* Responsive */
    @media (max-width: 1200px) {
        .modal-table tr {
            grid-template-columns: 1fr 1fr 1fr;
        }
    }
    @media (max-width: 900px) {
        .modal-table tr {
            grid-template-columns: 1fr 1fr;
        }
    }
    @media (max-width: 768px) {
        .modal-content {
            padding: 20px;
            max-width: 95%;
        }
        .modal-table tr {
            grid-template-columns: 1fr;
        }
    }
   .checklist-multiple {
    width: 100%;
    min-height: 100px;
    max-height: 130px;
    overflow-y: auto;
    border: 1px solid #ccc;
    border-radius: 6px;
    padding: 4px 6px;
    font-size: 12px;
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    background-color: #fff;
    box-sizing: border-box;
    outline: none;
}

.checklist-multiple option {
    padding: 4px 6px;
    border-radius: 3px;
}

.checklist-multiple option:checked {
    background: #0078d4 linear-gradient(0deg, #0078d4 0%, #0078d4 100%);
    color: #fff;
}

.checklist-multiple:focus {
    outline: 2px solid #0078d4;
    border-color: #0078d4;
}
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="SegundaCajaOpaca" style="width: 750px; margin: 0 auto;">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">&nbsp;GESTIONAR LAS INCAPACIDADES DEL FORMULARIO</h2>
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
    <br /><br />
    <!-- GridView -->
       <div style="text-align: center;">
        <div class="scroll-container">
            <asp:GridView ID="GridView1" runat="server"
                AutoGenerateColumns="False"
                CssClass="Grilla"
                PageSize="40"
                AllowPaging="True"
                OnPageIndexChanging="GridView1_PageIndexChanging"
                GridLines="None"
                ShowFooter="True"
                DataKeyNames="ESTADO_CARGA,NO_RADICACION,NIT,NUMERO_IDENTIFICACION">
                <Columns>
                    <asp:TemplateField HeaderText="ESTADO">
                        <ItemTemplate>
                            <%# Eval("ESTADO_CARGA") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtESTADOCARGAFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="NO.RADICACION">
                        <ItemTemplate>
                            <%# Eval("NO_RADICACION") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtNUMRADICACIONWEBFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="NIT">
                        <ItemTemplate>
                            <%# Eval("NIT") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtNITFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="CEDULA">
                        <ItemTemplate>
                            <%# Eval("NUMERO_IDENTIFICACION") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtNumeroIdentificacionFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="FECHA SISTEMA">
                        <ItemTemplate>
                            <%# Eval("FECRECEMP", "{0:yyyy-MM-dd}") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtFechaRecepFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="FEC.INICIO">
                        <ItemTemplate>
                            <%# Eval("FECHA_INICIO_INCAPACIDAD", "{0:yyyy-MM-dd}") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtFechaIniFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="FEC.FIN">
                        <ItemTemplate>
                            <%# Eval("FECHA_FIN_INCAPACIDAD", "{0:yyyy-MM-dd}") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtFechaFinFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                        <asp:TemplateField HeaderText="DIAS" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                        <ItemTemplate>
                            <%# Eval("DIAS_INCAPACIDAD") %>
                        </ItemTemplate>
                        <FooterTemplate>
                            <asp:TextBox ID="txtDiasIncapFooter" runat="server" CssClass="editable" />
                        </FooterTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="" HeaderStyle-Width="20px" ItemStyle-Width="35px">
                        <FooterTemplate>
                            <asp:Button ID="btnAgregarFila" runat="server" Text="+" CssClass="btnAgregarFila" OnClick="btnAgregarFila_Click" />
                        </FooterTemplate>
                    </asp:TemplateField>
                   <asp:TemplateField HeaderText="PDF" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                        <ItemTemplate>
                            <asp:ImageButton ID="UnirYDescargarPdfs" runat="server"
                                ImageUrl="~/Imagenes/seleccionar.png"
                                Height="15px"
                                CommandName="UnirPDF"
                                CommandArgument='<%# Eval("NO_RADICACION") & "|" & Eval("NUMERO_IDENTIFICACION") %>' />
                        </ItemTemplate>
                    </asp:TemplateField>
                    <asp:TemplateField HeaderText="EDIT" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                            <ItemTemplate>
                                <asp:ImageButton ID="btnEditarRegistro" runat="server"
                                    ImageUrl="~/Imagenes/editar.png"  
                                    Width="18px"
                                    ToolTip="Editar"
                                    CommandName="EditarRegistro"
                                    CommandArgument='<%# Eval("NO_RADICACION") & "|" & Eval("NUMERO_IDENTIFICACION") %>' />
                            </ItemTemplate>
                        </asp:TemplateField>
                    <asp:TemplateField HeaderText="CARTA" HeaderStyle-Width="35px" ItemStyle-Width="35px">
                            <ItemTemplate>
                                <asp:ImageButton ID="btnCartaAlcance" runat="server"
                                    ImageUrl="~/Imagenes/carta.png"
                                    Width="18px"
                                    ToolTip="Generar carta de alcance"
                                    CommandName="CartaAlcance"
                                    Visible='<%# Eval("ESTADO_CARGA").ToString().ToUpper() = "DUPLICADA" %>'
                                    CommandArgument='<%# Eval("NO_RADICACION") & "|" & Eval("NUMERO_IDENTIFICACION") %>' />
                            </ItemTemplate>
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
    <!-- Botones de acción -->
    <div class="botones-contenedor">
        <asp:Button ID="btnDescargarExcel" runat="server" 
            Text="Excel Husi" 
            CssClass="btn-accion" 
            OnClick="btnDescargarExcel_Click" 
           Visible="false" />
        <asp:Button ID="btnCargar" runat="server" 
            Text="Cargar Incapacidades" 
            CssClass="btn-accion" 
            OnClick="btnCargar_Click" 
            Visible="false" />
        <asp:Button ID="btnAzure" runat="server" 
            Text="Cargar Azure" 
            CssClass="btn-accion" 
            OnClick="btnAzure_Click" 
            Visible="false" />
        <asp:Button ID="btnDescargarPdfs" runat="server" 
            Text="Descargar Carpeta" 
            CssClass="btn-accion" 
            OnClick="btnDescargarPdfs_Click" 
            Visible="false" />  
        <asp:Button ID="btnEnvairCorreo" runat="server" 
            Text="Enviar Correos" 
            CssClass="btn-accion" 
            OnClick="btnEnvairCorreo_Click" 
            Visible="false" />
        <asp:Button ID="btnExcelVpn" runat="server" 
            Text="VPN" 
            CssClass="btn-accion" 
            OnClick="btnExcelVpn_Click" 
            Visible="false" />
          <asp:Button ID="imgbttActualizar_Click" runat="server" 
              Text="Actualizar" 
              CssClass="btn-accion" 
              OnClick="btnActualizar_Click" 
              Visible="false" />
        <asp:Button ID="btnEliminar" runat="server" 
            Text="Eliminar Seleccionados" 
            CssClass="btn-accion" 
            OnClick="btnEliminar_Click" 
            Visible="false" 
            OnClientClick="return confirm('¿Está seguro de eliminar los registros seleccionados?');" />
    </div>
    <asp:Label ID="lblMensaje" runat="server" ForeColor="Red" /> 
    <!-- Modal Editar -->
    <div id="modalEditar" runat="server" ClientIDMode="Static">
        <div class="modal-content">
            <span id="cerrarModalEditar" class="close">&times;</span>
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
                </tr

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
                    <td><label>Entidad:</label></td>
                    <td><asp:TextBox ID="txtCODEPS" runat="server" CssClass="editable" /></td>
                    <td><label>Fecha Causacion:</label></td>
                    <td><asp:TextBox ID="txtFECCAU" runat="server" CssClass="editable" /></td>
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
                    <td><label>Fecha Ingreso sistema:</label></td>
                    <td><asp:TextBox ID="txtFEC_RADICACION_SIST" runat="server" CssClass="editable" TextMode="Date" /></td>
                </tr>
                <tr>
                    <td><label>Incapacidad Medica:</label></td>
                    <td><asp:TextBox ID="txtDOC_INCAP_MEDICA" runat="server" CssClass="editable" /></td>
                    <td><label>Historial Clinica:</label></td>
                    <td><asp:TextBox ID="txtDOC_RESUMEN_ATENCION" runat="server" CssClass="editable" /></td>
                </tr>
                    <tr>
                        <td style="display:none;"><label>Fotocopia Documento:</label></td>
                        <td style="display:none;"><asp:TextBox ID="txtDOC_FOTO_CEDULA" runat="server" CssClass="editable" /></td>
                        <td><label>Registro civil:</label></td>
                        <td><asp:TextBox ID="txtDOC_REG_CIV_NACIMIENTO" runat="server" CssClass="editable" /></td>
                    </tr>
                <tr>
                    <td><label>Furips:</label></td>
                    <td><asp:TextBox ID="txtDOC_FURIPS" runat="server" CssClass="editable" /></td>
                    <td><label>TXTMEDRM:</label></td>
                    <td><asp:TextBox ID="txtTXTMEDRM" runat="server" CssClass="editable" /></td>
                </tr>
                 <tr>
                     <td><label>Observacion fyf:</label></td>
                     <td><asp:TextBox ID="txtObservacionfyf" runat="server" CssClass="editable" /></td>                 
                 </tr>
            </table>

            <asp:Button ID="btnActualizarModal" runat="server" Text="Actualizar" CssClass="btn-accion" OnClick="btnActualizarModal_Click" />
        </div>
    </div>
    <!-- Modal Carta de Alcance -->
        <div id="modalCarta" ClientIDMode="Static" style="display:none; position:fixed; z-index:99999; top:0; left:0; width:100%; height:100%; background:rgba(0,0,0,0.6); justify-content:center; align-items:center;">
            <div class="modal-content" style="width:40%; max-width:600px;">
                <span id="cerrarModalCarta" class="close">&times;</span>
                <h3>Carta de Alcance a Radicación</h3>

                <asp:HiddenField ID="hfCartaNoRad" runat="server" />
                <asp:HiddenField ID="hfCartaNumIdent" runat="server" />
<table class="modal-table" style="grid-template-columns: 1fr;">
    <tr>
        <td>
            <label>Documentos soporte a anexar:</label>
            <asp:ListBox ID="lstDocumentosAnexo" runat="server" 
                CssClass="checklist-multiple" 
                SelectionMode="Multiple"
                Rows="5"
                Width="100%" />
        </td>
    </tr>
    <tr>
        <td>
            <label>Notificar a los correos:</label>
            <asp:ListBox ID="lstCorreosNotificacion" runat="server" 
                CssClass="checklist-multiple" 
                SelectionMode="Multiple"
                Rows="5"
                Width="100%" />
        </td>
    </tr>
</table>

                <asp:Button ID="btnGenerarCarta" runat="server" Text="Generar carta"
                    CssClass="btn-accion" OnClick="btnGenerarCarta_Click" />
            </div>
        </div>
    <!-- Modal Resultado -->
    <div id="resultadoModal" ClientIDMode="Static">
        <div class="modal-content">
            <span id="cerrarModal" class="close">&times;</span>
            <pre id="modalMensaje"></pre>
        </div>
    </div>
   <script type="text/javascript">
       function guardarValor(cell) {
           console.log("Nuevo valor:", cell.innerText);
       }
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
           var mensajeContainer = document.getElementById("modalMensaje");
           mensajeContainer.textContent = mensaje;
           modal.classList.add("show");
       }
       document.addEventListener("DOMContentLoaded", function () {
           var cerrarModal = document.getElementById("cerrarModal");
           var cerrarModalEditar = document.getElementById("cerrarModalEditar");
           var modalEditar = document.getElementById("modalEditar");
           var resultadoModal = document.getElementById("resultadoModal");
           if (cerrarModal) {
               cerrarModal.addEventListener("click", function () {
                   resultadoModal.classList.remove("show");
               });
           }
           if (cerrarModalEditar) {
               cerrarModalEditar.addEventListener("click", function () {
                   modalEditar.classList.remove("show");
               });
           }
           window.addEventListener("click", function (event) {
               if (event.target === resultadoModal) {
                   resultadoModal.classList.remove("show");
               }
               if (event.target === modalEditar) {
                   modalEditar.classList.remove("show");
               }
           });
       });
       var cerrarModalCarta = document.getElementById("cerrarModalCarta");
       var modalCarta = document.getElementById("modalCarta");
       if (cerrarModalCarta) {
           cerrarModalCarta.addEventListener("click", function () {
               modalCarta.style.display = "none";
           });
       }
       if (modalCarta) {
           window.addEventListener("click", function (event) {
               if (event.target === modalCarta) {
                   modalCarta.style.display = "none";
               }
           });
       }
   </script>
</asp:Content>