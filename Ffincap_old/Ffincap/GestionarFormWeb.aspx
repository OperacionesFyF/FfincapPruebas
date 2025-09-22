<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="GestionarFormWeb.aspx.vb" Inherits="Ffincap.GestionarFormWeb" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>

  <style type="text/css">
.scroll-container {
    width: 1500px;          
    margin: 0 auto;     
    overflow-x: auto;     
    overflow-y: auto;     
    max-height: 400px;  
    white-space: nowrap;
    border: 1px solid #ccc;
}


    .editable {
        min-width: 100px;
        padding: 4px;
        border: 1px dashed #ccc;
        background-color: #f9f9f9;
        cursor: text;
    }

    .editable:focus {
        outline: 2px solid #0078d4;
        background-color: #fff;
    }

   .Grilla {
    table-layout: auto;
    width: 100%;
    white-space: nowrap;
}

   .SegundaCajaOpaca{

   }
   .botones-contenedor {
    display: flex;
    justify-content: center;
    gap: 20px;
    flex-wrap: wrap; 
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
}

.btn-accion:hover {
    background-color: #0056b3;
}

.modal {
  display: none; 
  position: fixed; 
  z-index: 1000; 
  top: 0; 
  left: 0;
  width: 100%; 
  height: 100%; 
  background: rgba(0,0,0,0.5);
  justify-content: center; 
  align-items: center;
}

.modal-content {
  background: #fff;
  padding: 20px 25px;
  border: 2px solid #00cc66;
  border-radius: 12px;
  width: 90%;
  max-width: 600px;
  box-shadow: 0 8px 25px rgba(0,0,0,0.3);
  animation: fadeIn 0.3s ease;
}

.close {
  color: #666;
  float: right;
  font-size: 26px;
  font-weight: bold;
  cursor: pointer;
}

.close:hover {
  color: #000;
}

@keyframes fadeIn {
  from { transform: scale(0.9); opacity: 0; }
  to { transform: scale(1); opacity: 1; }
}

</style>




</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <div class="SegundaCajaOpaca" style="width: 750px; margin: 0 auto;">

        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">&nbsp;GESTIONAR LAS INCAPACIDADES DEL FORMULARIO</h2>
        </div>

        <table id="tblExcepcion"  runat="server" width="100%">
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
                <td class="primeraColumna" width="15%" >
                </td>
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
 
 <tr>
  <td align="center" colspan="3">
    <div class="scroll-container">
      <asp:GridView ID="GridView1" runat="server"
          AutoGenerateColumns="False"
          CssClass="Grilla"
          PageSize="30"
          Width="2000px"
          AllowPaging="True"
          OnPageIndexChanging="GridView1_PageIndexChanging"
          GridLines="None"
          ShowFooter="True"
              DataKeyNames="NUM_RADICACION_WEB">

        <Columns>
           <asp:TemplateField HeaderText="NUM_RADICACION_WEB">
                      <ItemTemplate>
                        <%# Eval("NUM_RADICACION_WEB") %>
                      </ItemTemplate>
                      <FooterTemplate>
                        <asp:TextBox ID="txtNUMRADICACIONWEBFooter" runat="server" CssClass="editable" />
                      </FooterTemplate>
            </asp:TemplateField>

           <asp:TemplateField HeaderText="NIT">
                <ItemTemplate>
                    <asp:TextBox ID="txtNIT" runat="server" CssClass="editable" Text='<%# Bind("NIT") %>' />
                </ItemTemplate>
                <FooterTemplate>
                    <asp:TextBox ID="txtNITFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="OBSERVACION">
                <ItemTemplate>
                    <asp:TextBox ID="txtOBSERVACION" runat="server" CssClass="editable" Text='<%# Bind("OBSERVACION") %>' />
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtOBSERVACIONFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="Número identificación">
                <ItemTemplate>
                    <asp:TextBox ID="txtNumeroIdentificacion" runat="server" CssClass="editable" Text='<%# Bind("NUMERO_IDENTIFICACION") %>'/>
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtNumeroIdentificacionFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>           
            <asp:TemplateField HeaderText="FECHA_RECEP_EMPRESA">
                <ItemTemplate>
                     <asp:TextBox ID="txtFechaRecep" runat="server" CssClass="editable" Text='<%#Bind("FECHA_RECEP_EMPRESA", "{0:yyyy-MM-dd}") %>' /> 
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFechaRecepFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="Fecha Inicio">
                <ItemTemplate>
                      <asp:TextBox ID="txtFechaIni" runat="server" CssClass="editable" Text='<%# Bind("FECHA_INICIA_INCAP", "{0:yyyy-MM-dd}") %>'/>
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFechaIniFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="Fecha Fin">
                <ItemTemplate>
                       <asp:TextBox ID="txtFechaFin" runat="server" CssClass="editable" Text='<%# Bind("FECHA_FINAL_INCAP", "{0:yyyy-MM-dd}") %>'/>
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFechaFinFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="Días incapacidad">
                <ItemTemplate>
                       <asp:TextBox ID="txtDiasIncap" runat="server" CssClass="editable" Text='<%# Bind("DIAS_INCAPACIDAD") %>'/>
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtDiasIncapFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="Fecha FF">
                <ItemTemplate>
                    <asp:TextBox ID="txtFechaFF" runat="server" CssClass="editable" Text='<%# Bind("FECHA_FF", "{0:yyyy-MM-dd}") %>'/>
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFechaFFFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="DIAGNOSTICO">
                <ItemTemplate>
                    <asp:TextBox ID="txtDiagnostico" runat="server" CssClass="editable" Text='<%# Bind("DIAGNOSTICO") %>'/>                    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtDiagnosticoFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="CODEPS" Visible="false">
                <ItemTemplate>
                    <asp:TextBox ID="txtCodeps" runat="server" CssClass="editable" Text='<%# Bind("CODEPS") %>'/>                    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtCodepsFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="FECHA_CAUSACION">
                <ItemTemplate>
                    <asp:TextBox ID="txtFechaCausacion" runat="server" CssClass="editable" Text='<%# Bind("FECHA_CAUSACION", "{0:yyyy-MM-dd}") %>'/>                    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFechaCausacionFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="ORIGEN_ENFERMEDAD">
                <ItemTemplate>
                    <asp:TextBox ID="txtOrigen" runat="server" CssClass="editable" Text='<%# Bind("ORIGEN_ENFERMEDAD") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtOrigenFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="TIPO_CONTINGENCIA">
                <ItemTemplate>
                    <asp:TextBox ID="txtTipoContingencia" runat="server" CssClass="editable" Text='<%# Bind("TIPO_CONTINGENCIA") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtTipoContingenciaFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="TIPO_ATENCION">
                <ItemTemplate>
                    <asp:TextBox ID="txtTipoAtencion" runat="server" CssClass="editable" Text='<%# Bind("TIPO_ATENCION") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtTipoAtencionFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="TRAMITE">
             <ItemTemplate>
                 <asp:TextBox ID="txtTRAMITE" runat="server" CssClass="editable" Text='<%# Bind("TRAMITE") %>'/>    
             </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtTRAMITEFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
         </asp:TemplateField>
            <asp:TemplateField HeaderText="TOTAL_DOC_ENTREGADOS">
                <ItemTemplate>
                    <asp:TextBox ID="txtTotalDoc" runat="server" CssClass="editable" Text='<%# Bind("TOTAL_DOC_ENTREGADOS") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtTotalDocFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="DOCUMENTO_ANEXO" Visible="false">
                <ItemTemplate>
                    <asp:TextBox ID="txtdocumetnoAnex" runat="server" CssClass="editable" Text='<%# Bind("DOCUMENTO_ANEXO") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtdocumetnoAnexFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="OBSERVACIONES_DOCS">
                <ItemTemplate>
                  <asp:TextBox ID="txtObervacioneDocs" runat="server" CssClass="editable" Text='<%# Bind("OBSERVACIONES_DOCS") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtObervacioneDocsFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="FEC_RADICACION_SIST">
                <ItemTemplate>
                    <asp:TextBox ID="txtFecRdicS" runat="server" CssClass="editable" Text='<%# Bind("FEC_RADICACION_SIST", "{0:yyyy-MM-dd}") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFecRdicSFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="DOC_INCAP_MEDICA">
                <ItemTemplate>
                    <asp:TextBox ID="txtDocIncap" runat="server" CssClass="editable" Text='<%# Bind("DOC_INCAP_MEDICA") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtDocIncapFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="DOC_RESUMEN_ATENCION">
                <ItemTemplate>
                    <asp:TextBox ID="txtDocResumen" runat="server" CssClass="editable" Text='<%# Bind("DOC_RESUMEN_ATENCION") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtDocResumenFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="DOC_FOTO_CEDULA">
                <ItemTemplate>
                    <asp:TextBox ID="txtDocCedula" runat="server" CssClass="editable" Text='<%# Bind("DOC_FOTO_CEDULA") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtDocCedulaFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="DOC_REG_CIV_NACIMIENTO">
                <ItemTemplate>
                    <asp:TextBox ID="txtRegCiv" runat="server" CssClass="editable" Text='<%# Bind("DOC_REG_CIV_NACIMIENTO") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtRegCivFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
            <asp:TemplateField HeaderText="DOC_FURIPS">
                <ItemTemplate>
                    <asp:TextBox ID="txtFurips" runat="server" CssClass="editable" Text='<%# Bind("DOC_FURIPS") %>'/>    
                </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFuripsFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
            </asp:TemplateField>
                <asp:TemplateField HeaderText="DOC_INCAP_MEDICA_MADRE" Visible="false">
                    <ItemTemplate>
                        <asp:TextBox ID="txtDocIncMad" runat="server" CssClass="editable" Text='<%# Bind("DOC_INCAP_MEDICA_MADRE") %>'/>    
                    </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtDocIncMadFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
                </asp:TemplateField>

            <asp:TemplateField HeaderText="TIPLOT">
            <ItemTemplate>
                <asp:TextBox ID="txtTIPLOT" runat="server" CssClass="editable" />    
            </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtTIPLOTFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
        </asp:TemplateField>

            
            <asp:TemplateField HeaderText="CAUDEV">
            <ItemTemplate>
                <asp:TextBox ID="txtCAUDEV" runat="server" CssClass="editable" />    
            </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtCAUDEVFooter" runat="server" CssClass="editable" />
                </FooterTemplate>
        </asp:TemplateField>

            
            <asp:TemplateField HeaderText="FLGREL">
            <ItemTemplate>
                <asp:TextBox ID="txtFLGREL" runat="server" CssClass="editable" />    
            </ItemTemplate>
                 <FooterTemplate>
                    <asp:TextBox ID="txtFLGRELFooter" runat="server" CssClass="editable" />
                </FooterTemplate>       
                </asp:TemplateField>

                <asp:TemplateField HeaderText="TXTMEDRM">
                <ItemTemplate>
                    <asp:TextBox ID="txtTXTMEDRM" runat="server" CssClass="editable" />    
                </ItemTemplate>
                   <FooterTemplate>
                    <asp:TextBox ID="txtTXTMEDRMFooter" runat="server" CssClass="editable" />
                </FooterTemplate>          
                </asp:TemplateField>
     <asp:TemplateField>
  <FooterTemplate>
    <asp:Button ID="btnAgregarFila" runat="server" Text="+" CssClass="btnAgregarFila" OnClick="btnAgregarFila_Click" />
  </FooterTemplate>
</asp:TemplateField>


         <asp:TemplateField HeaderText="Descargar Pdf">
    <ItemTemplate>
        <asp:ImageButton ID="UnirYDescargarPdfs" runat="server"
            ImageUrl="~/Imagenes/seleccionar.png"
            Height="15px"
            CommandName="UnirPDF"
            CommandArgument='<%# Eval("NUM_RADICACION_WEB") & "|" & Eval("NUMERO_IDENTIFICACION") %>' />
    </ItemTemplate>
</asp:TemplateField>

 

            <asp:TemplateField HeaderText="Seleccionar">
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
        <PagerStyle CssClass="pgr" />
        <RowStyle HorizontalAlign="Left" />
    </asp:GridView>
</td>

 </tr>
     <tr>
  <td colspan="6" style="text-align: center; padding: 20px 0;">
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
            Text="Descargar Carpeta " 
            CssClass="btn-accion" 
            OnClick="btnDescargarPdfs_Click" 
         Visible="false" />
        
        <asp:Button ID="btnEnvairCorreo" runat="server" 
            Text="Enviar Correos " 
            CssClass="btn-accion" 
            OnClick="btnEnvairCorreo_Click" 
         Visible="false" />

          <asp:Button ID="btnExcelVpn" runat="server" 
      Text="VPN " 
      CssClass="btn-accion" 
      OnClick="btnExcelVpn_Click" 
   Visible="false" />
<asp:Label ID="lblMensaje" runat="server" ForeColor="Red" />

              
    
    </div>


  </td>
</tr>
<div id="resultadoModal" class="modal">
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
        modal.style.display = "flex";
    }

    document.addEventListener("DOMContentLoaded", function () {

        document.getElementById("cerrarModal").addEventListener("click", function () {
            document.getElementById("resultadoModal").style.display = "none";
        });


        window.addEventListener("click", function (event) {
            var modal = document.getElementById("resultadoModal");
            if (event.target === modal) {
                modal.style.display = "none";
            }
        });
    });
</script>


</asp:Content>