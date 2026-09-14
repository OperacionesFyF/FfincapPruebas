<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CargarManualRecursosHumanos.aspx.vb" Inherits="Ffincap.CargarManualRecursosHumanos" %>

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
            var ddl = document.getElementById('<%= ddlObservaciones.ClientID %>');
    var selectedValue = ddl.value;

    if (selectedValue === "") {
        alert("Debe seleccionar una observación.");
        return false;
    }

            document.getElementById('<%= ObservacionHidden.ClientID %>').value = selectedValue;
            return true;
        }

    </script>


 <style>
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
        padding: 12px 20px;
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
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="SegundaCajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">&nbsp;INFORMACION KACTUS</h2>
        </div>

        <table id="tblExcepcion"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumRadicadoPosExi" runat="server" Text="Secuencial Kactus:" CssClass="SeguFijoLabel"/>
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
                    <asp:Label ID="lblNombrePosExi" runat="server" Text="Nombre:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNombrePosExi" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiagnosticoPosExi" runat="server" Text="Concepto:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtDiagnosticoPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFFPosExi" runat="server" Text="Fecha Radicacion:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFFPosExi" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecIniciaPosExi" runat="server" Text="Fecha inicia:" CssClass="SeguFijoLabel"/>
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
                    <asp:Label ID="lblDiasIncPosExi" runat="server" Text="Dias incapacidad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDiasIncPosExi" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>    

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblOriEnfermedadPosExi" runat="server" Text="Origen enfermedad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtOriEnfermedadPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoContinPosExi" runat="server" Text="Observaciones:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoContinPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoAtePosExi" runat="server" Text="Tipo atención:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoAtePosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
            </tr> 

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTramitePosExi" runat="server" Text="Numero incapacidad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTramitePosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
            </tr> 

            <tr >
                    <td class="primeraColumna" width="13%">
                        <asp:Label ID="lblvalor" runat="server" Text="Valor incapacidad:" CssClass="SeguFijoLabel"/>
                    </td>
                    <td width="21%">
                        <asp:TextBox class="seleccion" ID="txtValor" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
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
            <asp:TextBox ID="txtNumRadicado" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna" width="13%">
            <asp:Label ID="lblNumIdentificacion" runat="server" Text="Núm. identificación:" CssClass="SeguFijoLabel" />
        </td>
        <td width="21%">
            <asp:TextBox ID="txtNumIdentificacion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna" width="13%">
            <asp:Label ID="lblNit" runat="server" Text="Nit:" CssClass="SeguFijoLabel" />
        </td>
        <td width="21%">
            <asp:TextBox ID="txtNit" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
    </tr>

    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblNombre" runat="server" Text="Nombre:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtNombre" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblDiagnostico" runat="server" Text="Diagnóstico:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtDiagnostico" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblFecFF" runat="server" Text="Fecha F & F:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtFecFF" runat="server" CssClass="SeguTextBoxIngresoDatos" TextMode="Date" Enabled="False" />
        </td>
    </tr>

    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblFecInicia" runat="server" Text="Fecha inicia:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtFecInicia" runat="server" CssClass="SeguTextBoxIngresoDatos" TextMode="Date" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblFecFinal" runat="server" Text="Fecha final:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtFecFinal" runat="server" CssClass="SeguTextBoxIngresoDatos" TextMode="Date" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblDiasInc" runat="server" Text="Días incapacidad:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtDiasInc" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
    </tr>

    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblOriEnfermedad" runat="server" Text="Origen enfermedad:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtOriEnfermedad" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblTipoContin" runat="server" Text="Tipo contingencia:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtTipoContin" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblTipoAte" runat="server" Text="Tipo atención:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtTipoAte" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
    </tr>

    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblTramite" runat="server" Text="Trámite:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtTramite" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblValorIncap" runat="server" Text="Valor Incapacidad:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtValorIncap" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
        <td class="primeraColumna">
            <asp:Label ID="lblProrroga" runat="server" Text="Prorroga:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtProrroga" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </td>
    </tr>

    <tr>
        <td class="primeraColumna">
            <asp:Label ID="lblsecuencial" runat="server" Text="Secuencial:" CssClass="SeguFijoLabel" />
        </td>
        <td>
            <asp:TextBox ID="txtsecuencial" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="true" />
        </td>
        <td colspan="4"></td>
    </tr>

    <tr>
        <td colspan="6" style="text-align:center; padding: 20px;">
            <asp:LinkButton ID="Button1" runat="server" CssClass="BotonModerno" OnClick="btnDescargarPDF_Click">
                <i class="fas fa-file-pdf"></i> Descargar PDF
            </asp:LinkButton>
        </td>
    </tr>

    <tr>
        <td colspan="6">
            <asp:Button ID="btnRegistrar" runat="server" CssClass="miBoton btnRegistrar"
                Text="Coincidencia" OnClientClick="abrirModal(); return false;" />
            <asp:Button ID="btnRepetida" runat="server" Text="Sin coincidencia" CssClass="miBoton btnRegistrar" Style="background-color: #1AAD00" />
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


    </div>

<div id="modalObservacion" class="modal-overlay">
  <div class="modal-box">
    <div class="modal-header">
      <h5>Observación requerida</h5>
      <span class="modal-close" onclick="cerrarModal()">&times;</span>
    </div>
    <div class="modal-body">
      <asp:DropDownList ID="ddlObservaciones" runat="server" CssClass="form-control">
    <asp:ListItem Text="Seleccione una observación..." Value="" />
    <asp:ListItem Text="Traslape Fechas" Value="Traslape Fechas" />
    <asp:ListItem Text="Prórroga" Value="Prórroga" />
    <asp:ListItem Text="Valor Incapacidad" Value="Valor Incapacidad" />
    <asp:ListItem Text="Diferencia Valor" Value="Diferencia Valor" />
    <asp:ListItem Text="Error Digitacion" Value="Error Digitacion" />
     <asp:ListItem Text="REPETIDA" Value="REPETIDA" />
    <asp:ListItem Text="Otro" Value="Otro" />
</asp:DropDownList>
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


