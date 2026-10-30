<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="DetalleValidacion.aspx.vb" Inherits="Ffincap.DetalleValidacion" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>
   <link href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.0/css/all.min.css" rel="stylesheet" />
    <script type="text/javascript">
        function abrirModal() {
            document.getElementById("modalObservacion").classList.add("active");
        }
        function cerrarModal() {
            document.getElementById("modalObservacion").classList.remove("active");
        }
        function validarObservacion() {
            var ddl = document.getElementById('<%= ddlTIPOSPAG.ClientID %>');
            var selectedValue = ddl.value;
                        if (selectedValue === "") {
                            alert("Debe seleccionar una observación.");
                            return false;
                        }
                    document.getElementById('<%= ObservacionHidden.ClientID %>').value = selectedValue;
                    return true;
                }
    </script>
 <style type="text/css">
     .modal-overlay {
  display: none;
  position: fixed;
  z-index: 9999;
  left: 0; top: 0;
  width: 100%; height: 100%;
  background-color: rgba(0,0,0,0.5);
  justify-content: center;
  align-items: center;
}
.modal-overlay.active {
  display: flex;
}
.modal-box {
  background-color: white;
  padding: 20px;
  width: 400px;
  max-width: 90%;
  border-radius: 10px;
  box-shadow: 0 0 10px rgba(0,0,0,0.3);
  animation: fadeIn 0.3s ease-in-out;
}
.modal-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  font-size: 18px;
  font-weight: bold;
}
.modal-close {
  cursor: pointer;
  font-size: 24px;
  color: #888;
}
.modal-body {
  padding: 16px;
  font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
  background-color: #f8f9fa;
  border-top: 1px solid #dee2e6;
  border-bottom: 1px solid #dee2e6;
}
.modal-body textarea.form-control {
  width: 80%;
  min-height: 60px;
  padding: 12px 14px;
  font-size: 15px;
  font-family: 'Segoe UI', sans-serif;
  color: #333;
  background-color: #fff;
  border: 1px solid #ccc;
  border-radius: 10px;
  box-shadow: inset 0 1px 3px rgba(0,0,0,0.1);
  transition: border-color 0.2s ease, box-shadow 0.2s ease;
  resize: vertical;
}
.modal-body textarea.form-control:focus {
  border-color: #007bff;
  outline: none;
  box-shadow: 0 0 0 3px rgba(0,123,255,0.2);
}
.modal-body textarea.form-control::placeholder {
  color: #999;
  font-style: italic;
}
.modal-footer {
  margin-top: 15px;
  text-align: right;
}
.btn {
  padding: 8px 16px;
  border: none;
  border-radius: 6px;
  cursor: pointer;
}
.btn-primary {
  background-color: #007bff;
  color: white;
}
.btn-secondary {
  background-color: #6c757d;
  color: white;
  margin-left: 10px;
}
@keyframes fadeIn {
  from { opacity: 0; transform: translateY(-20px); }
  to { opacity: 1; transform: translateY(0); }
}
    .BotonModerno {
        background-color: #e74c3c;
        color: white;
        border: none;
        padding: 6px 10px;
        font-size: 16px;
        font-family: Arial, sans-serif;
        border-radius: 8px;
        cursor: pointer;
        transition: background-color 0.3s ease, transform 0.2s ease;
        display: inline-flex;
        align-items: center;
        gap: 10px;
    }
    .BotonModerno:hover {
        background-color: #c0392b;
        transform: scale(1.05);
    }
    .BotonModerno i {
        font-size: 18px;
    }
    /* === TABLAS DE DATOS (HISTÓRICO, ETC.) === */
.modern-grids {
    width: 90%;
    margin: 25px auto;
    border-collapse: collapse;
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    box-shadow: 0 2px 8px rgba(0,0,0,0.1);
    background: #fff;
    border-radius: 10px;
    overflow: hidden;
}

.modern-grids th {
    background-color: #3498db;
    color: white;
    font-weight: 600;
    padding: 12px;
    text-transform: uppercase;
    letter-spacing: 0.04em;
}

.modern-grids td {
    padding: 10px 14px;
    border-bottom: 1px solid #eee;
    font-size: 13px;
}

.modern-grids tr:hover {
    background-color: #f8faff;
    transition: 0.2s ease;
}

.SegundaCajaOpacaA {
    background-color: #f7f9fc;
    padding: 40px 50px;
    border-radius: 16px;
    box-shadow: 0 4px 14px rgba(0, 0, 0, 0.08);
    width: 70%;
    max-width: 1200px;
    margin: 40px auto; 
    display: flex;
    flex-direction: column;
    align-items: center; 
}

        .primeraColumna {
        text-align:center;
        }
.titulo-moderno {
  text-align: center;
  font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
  font-weight: 700;
  font-size: 1rem;
  color: #2c3e50;
  margin-bottom: 0.5rem;
  width: 100%;       
  position: relative;
}

.titulo-moderno::after {
  content: "";
  display: block;
  width: 80px;
  height: 4px;
  background-color: #3498db;
  margin: 0.5rem auto 0; 
  border-radius: 2px;
}
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="SegundaCajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">&nbsp;INFORMACION EPS </h2>
        </div>

        <table id="tblExcepcion"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumRadicadoPosExi" runat="server" Text="No_radicacion:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumRadicadoPosExi" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumIdentificacionPosExi" runat="server" Text="Núm. identificación:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumIdentificacionPosExi" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNitPosExi" runat="server" Text="Nit:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNitPosExi" runat="server"  CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiagnosticoPosExi" runat="server" Text="Estado carga:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtDiagnosticoPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFFPosExi" runat="server" Text="Fecha pago:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFFPosExi" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
              <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblOriEnfermedadPosExi" runat="server" Text="Causal:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtOriEnfermedadPosExi" runat="server" CssClass="textBoxIngresoDatos"  />
                </td>
             </tr>
            <tr >
              <td class="primeraColumna" width="13%">
                      <asp:Label ID="lblFecIniciaPosExi" runat="server" Text="Fecha inicio:" CssClass="SeguFijoLabel"/>
                  </td>
                  <td width="21%">
                      <asp:TextBox ID="txtFecIniciaPosExi" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                  </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFinalPosExi" runat="server" Text="Fecha final:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFinalPosExi" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiasIncPosExi" runat="server" Text="Dias Pagados:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDiasIncPosExi" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos"  />
                </td>
                  
            </tr>    
            <tr>       
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoContinPosExi" runat="server" Text="Numero Eps:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoContinPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoAtePosExi" runat="server" Text="Numero Solicitud" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoAtePosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>            
                    <td class="primeraColumna" width="13%">
                        <asp:Label ID="lblvalor" runat="server" Text="Valor Pagado:" CssClass="SeguFijoLabel"/>
                    </td>
                    <td width="21%">
                        <asp:TextBox class="seleccion" ID="txtValor" runat="server" CssClass="textBoxIngresoDatos" />
                    </td>
              </tr> 

             <tr>       
     <td class="primeraColumna" width="13%">
         <asp:Label ID="lbleps" runat="server" Text="Eps:" CssClass="SeguFijoLabel"/>
     </td>
     <td width="21%">
         <asp:TextBox class="seleccion" ID="txtEps" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
     </td>
  
   </tr> 

        </table>
    </div>
    <div class="SegundaCajaOpaca">
        <div class="fila-completa" id="titulo-caja-dos">
            <h2 class="titulo-form">&nbsp;INCAPACIDAD REGISTRADA EN EL SISTEMA</h2>
        </div>

       <table id="tblExcepcionDos" runat="server" width="100%">
<tr>
    <td class="primeraColumna" width="13%">
        <asp:Label ID="lblNumRadicado" runat="server" Text="Número radicado:" CssClass="SeguFijoLabel" />
    </td>
    <td width="21%">
        <asp:TextBox ID="txtNumRadicado" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="True" />
    </td>
    <td class="primeraColumna" width="13%">
        <asp:Label ID="lblNumIdentificacion" runat="server" Text="Núm. identificación:" CssClass="SeguFijoLabel" />
    </td>
    <td width="21%">
        <asp:TextBox ID="txtNumIdentificacion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="True" />
    </td>
   <td class="primeraColumna" width="13%">
        <asp:Label ID="lblNit" runat="server" Text="Nit:" CssClass="SeguFijoLabel" />
    </td>
    <td width="21%">
        <asp:DropDownList ID="ddlNit" runat="server" CssClass="SeguTextBoxIngresoDatos" />
    </td>
</tr>

<tr>
    <td class="primeraColumna">
        <asp:Label ID="lblNombre" runat="server" Text="Nombre:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtNombre" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="True" />
    </td>
    <td class="primeraColumna">
        <asp:Label ID="lblDiagnostico" runat="server" Text="Diagnóstico:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtDiagnostico" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="True" />
    </td>
    <td class="primeraColumna">
        <asp:Label ID="lblFecFF" runat="server" Text="Fecha F & F:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtFecFF" runat="server" CssClass="SeguTextBoxIngresoDatos" TextMode="Date" Enabled="True" />
    </td>
</tr>

<tr>
    <td class="primeraColumna">
        <asp:Label ID="lblFecInicia" runat="server" Text="Fecha inicia:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtFecInicia" runat="server" CssClass="SeguTextBoxIngresoDatos" TextMode="Date" Enabled="True" />
    </td>
    <td class="primeraColumna">
        <asp:Label ID="lblFecFinal" runat="server" Text="Fecha final:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtFecFinal" runat="server" CssClass="SeguTextBoxIngresoDatos" TextMode="Date" Enabled="True" />
    </td>
    <td class="primeraColumna">
        <asp:Label ID="lblDiasInc" runat="server" Text="Días incapacidad:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtDiasInc" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="True" />
    </td>
</tr>
    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblOriEnfermedad" runat="server" Text="Origen enfermedad:" CssClass="SeguFijoLabel" />
        </td>
        <td>
  <asp:DropDownList ID="ddlOriEnfermedad" runat="server" CssClass="SeguTextBoxIngresoDatos"  />

        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblTipoContin" runat="server" Text="Tipo contingencia:" CssClass="SeguFijoLabel" />
        </td>
        <td>
         <asp:DropDownList ID="ddlTipoContin" runat="server" CssClass="SeguTextBoxIngresoDatos" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblTipoAte" runat="server" Text="Tipo atención:" CssClass="SeguFijoLabel" />
        </td>
        <td>
     <asp:DropDownList ID="ddlTipoAte" runat="server" CssClass="SeguTextBoxIngresoDatos"  />

        </td>
    </tr>
    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblTramite" runat="server" Text="Trámite:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtTramite" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="true" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblValorIncap" runat="server" Text="Valor Incapacidad:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtValorIncap" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="true" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblProrroga" runat="server" Text="Prorroga:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtProrroga" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="true" />
        </td>
    </tr>
     <tr>
    <td class="primeraColumna">
        <asp:Label ID="lblObservaciones" runat="server" Text="Observaciones:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtObservaciones" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="true" />
    </td>
    <td class="primeraColumna">
        <asp:Label ID="lblValorAprobado" runat="server" Text="Valor Autorizado:" CssClass="SeguFijoLabel" />
    </td>
    <td>
        <asp:TextBox ID="txtValorAprobado" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="true" />
    </td>

</tr>


           
           <tr>
    <td colspan="6">
        <asp:Button ID="btnGuardarCambios" runat="server" Text="Guardar" CssClass="miBoton btnRegistrar" OnClick="btnGuardarCambios_Click" />
        <asp:Button ID="btnRegistrar" runat="server" CssClass="miBoton btnRegistrar"
            Text="Coincidencia" OnClientClick="abrirModal(); return false;" />
        <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar" Visible="false" />
    </td>
</tr>
  
   
           
           <tr>
        <td colspan="6">
            <asp:HiddenField ID="hdfNit" runat="server" />
            <asp:HiddenField ID="hdfId" runat="server" />
            <asp:HiddenField ID="hdfNumeroIdenti" runat="server" />
            <asp:HiddenField ID="hdfFecIni" runat="server" />
            <asp:HiddenField ID="hdfFecFin" runat="server" />
            <asp:HiddenField ID="hdfDias" runat="server" />
            <asp:HiddenField ID="hdfSecuancial" runat="server" />
                                <asp:HiddenField ID="hdfNumRadicado" runat="server" Value="0" />

             <asp:HiddenField ID="hdfNitSesion" runat="server" Value="0" />
        </td>
    </tr>
    <tr>
        <td>
            <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false" />
        </td>
        <td colspan="5">
            <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false" />
        </td>
    </tr>
    <tr>
        <td>
            <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
        </td>
        <td colspan="5">
            <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
        </td>
    </tr>
    <tr>
        <td>
            <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
        </td>
        <td colspan="5">
            <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
        </td>
    </tr>
</table>
     <table class="datagridListado" width="100%" >
         <tr>
             <td align="center">
                 <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="9" CssClass="Grilla" DataKeyNames="NUMRAD,IDPAGO" 
                     ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="5" Width="50%" AllowPaging="True" 
                     OnPageIndexChanging="grdConfi_PageIndexChanging">
                     <AlternatingRowStyle CssClass="alt" />
                     <Columns>
                         <asp:BoundField DataField="NUMRAD" Visible="False" />
                         <asp:BoundField DataField="IDPAGO" HeaderText="IDPAGO" SortExpression="IDPAGO" Visible="False" />
                         <asp:BoundField DataField="NUMDIAREC" HeaderText="Número días reconocodidos">
                             <HeaderStyle HorizontalAlign="Center" />
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:BoundField>
                         <asp:BoundField DataField="VALAPR" HeaderText="Valor aprobado" DataFormatString="{0:n0}">
                             <HeaderStyle HorizontalAlign="Center" />
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:BoundField>
                         <asp:BoundField DataField="NUMAUTPAG" HeaderText="Autoriza pago">
                             <HeaderStyle HorizontalAlign="Center" />
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:BoundField>
                         <asp:BoundField DataField="FECCOB" HeaderText="Fecha cobro" DataFormatString="{0:dd/MM/yyyy}">
                             <HeaderStyle HorizontalAlign="Center" />
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:BoundField>
                         <asp:BoundField DataField="OBSERV" HeaderText="Observación">
                             <HeaderStyle HorizontalAlign="Center" />
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:BoundField>
                         <asp:BoundField DataField="FECPAG" HeaderText="Fecha pago" DataFormatString="{0:dd/MM/yyyy}">
                             <HeaderStyle HorizontalAlign="Center" />
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:BoundField>
                         <asp:BoundField DataField="NUMCOMPAG" HeaderText="Comprobante Pago">
                             <HeaderStyle HorizontalAlign="Center" />
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:BoundField>                     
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

    </div>
    <script type="text/javascript">
        function toggleDetalle() {
            var grid = document.getElementById("gridDetalleContainer");
            var icon = document.getElementById("toggleDetalleIcon");

            if (grid.style.display === "none") {
                grid.style.display = "block";
                icon.textContent = "▼";
            } else {
                grid.style.display = "none";
                icon.textContent = "►";
            }
        }
        function mostrarOpcionesPosicion(input) {
            if (input.files && input.files.length > 0) {
                document.getElementById('divPosicion').style.display = 'block';
                document.getElementById('btnConfirmarSubida').style.display = 'inline-block';
            } else {
                document.getElementById('divPosicion').style.display = 'none';
                document.getElementById('btnConfirmarSubida').style.display = 'none';
            }
        }
    </script>
 <div style="text-align:center; padding: 20px;">

         <asp:LinkButton ID="Button1" runat="server" CssClass="BotonModerno" OnClick="btnDescargarPDF_Click">
<i class="fas fa-file-pdf"></i> Descargar PDF
         </asp:LinkButton>
             <asp:Button ID="btnSubirPDF" runat="server" Text="⬆️ Subir PDF" CssClass="BotonModernoSecundario" OnClick="btnSubirPDF_Click" />
</div>

 
<div style="text-align:center; padding: 20px;" runat="server" id="divUploadControls" visible="false" class="DivUploadElegante">
    <asp:FileUpload ID="fuPDF" runat="server" CssClass="FileUploadElegante" 
        onchange="mostrarOpcionesPosicion(this)" />
    <br />
    <div id="divPosicion" style="display:none; margin: 10px; padding: 10px; background:#f0f0f0; border-radius:5px;">
        <strong>¿Dónde desea insertar el PDF?</strong><br />
        <asp:RadioButtonList ID="rblPosicion" runat="server" RepeatDirection="Horizontal">
            <asp:ListItem Value="primero" Text="⬆️ Insertar al inicio" Selected="True" />
            <asp:ListItem Value="ultimo" Text="⬇️ Insertar al final" />
        </asp:RadioButtonList>
        <br />
        <asp:Button ID="btnConfirmarSubida" runat="server" Text="✅ Confirmar Subida"
            CssClass="BotonModerno" OnClick="btnConfirmarSubida_Click"
            ClientIDMode="Static" style="display:none;" />
    </div>
</div>   




<div class="d-flex justify-content-center w-100 flex-column align-items-center">
    <br />
    <div id="toggleContainer" style="cursor: pointer;" onclick="toggleGrid()">
        <h1 class="titulo-moderno">
            HISTORIAL INCAPACIDADES
            <span id="toggleIcon" style="font-size: 20px;">▼</span>
        </h1>
    </div>
    <br />
    <div id="gridContainer">
       <asp:GridView 
    ID="gvContabilidad" 
    runat="server" 
    CssClass="modern-grids"
    GridLines="None"
    AutoGenerateColumns="False"
    ShowFooter="True"
    style="margin: 0 auto; width: auto;">

            <Columns>
               <asp:BoundField DataField="NO_RADICACION" HeaderText="NO_RADICACION" />
               <asp:BoundField DataField="DIAGNOSTICO" HeaderText="DIAG" />           
               <asp:BoundField DataField="VALINC" HeaderText="Valor" DataFormatString="{0:N0}" />
               <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="FECHA INICIO" DataFormatString="{0:dd/MM/yyyy}" />
               <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="FECHA FIN" DataFormatString="{0:dd/MM/yyyy}" /> 
               <asp:BoundField DataField="FECHA_RECEPCION" HeaderText="FECHA RECEPCION" DataFormatString="{0:dd/MM/yyyy}" />
               <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="DIAS" />
               <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="ESTADO" />
               <asp:BoundField DataField="VALAPR" HeaderText="VALOR PAGADO" />
            </Columns>
        </asp:GridView>
    </div>
</div>
    <script type="text/javascript">
        function toggleGrid() {
            var grid = document.getElementById("gridContainer");
            var icon = document.getElementById("toggleIcon");

            if (grid.style.display === "none") {
                grid.style.display = "block";
                icon.textContent = "▼";
            } else {
                grid.style.display = "none";
                icon.textContent = "►";
            }
        }
    </script>
<div id="modalObservacion" class="modal-overlay">
  <div class="modal-box">
    <div class="modal-header">
      <h5>Observación requerida</h5>
      <span class="modal-close" onclick="cerrarModal()">&times;</span>
    </div>
    <div class="modal-body">
    <asp:DropDownList ID="ddlTIPOSPAG" runat="server" CssClass="textBoxDatosIngreso" Width="350px" />
        <asp:HiddenField ID="ObservacionHidden" runat="server" />
    </div>
    <div class="modal-footer">
      <asp:Button ID="btnConfirmarObservacion" runat="server" Text="Confirmar"
          CssClass="btn btn-primary"
          OnClick="btnRegistrar_Click"
          OnClientClick="return validarObservacion();" />
      <button type="button" class="btn btn-secondary" onclick="cerrarModal()">Cancelar</button>
    </div>
  </div>
</div>

<script type="text/javascript" src="https://code.jquery.com/jquery-3.5.1.min.js"></script>
<script type="text/javascript" src="https://stackpath.bootstrapcdn.com/bootstrap/4.5.2/js/bootstrap.min.js"></script>



</asp:Content>

