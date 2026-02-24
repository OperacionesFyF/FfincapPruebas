<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoTesoria.aspx.vb" Inherits="Ffincap.ListadoTesoria" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
<style>
    .contenedorCentro {
        display: flex;
        flex-direction: row;
        align-items: stretch;
        flex-wrap: wrap;
    }
    .cajaOpaca {
        width: 45% !important;
        max-width: 100% !important;
        box-sizing: border-box;
        flex: 0 0 45%;
    }
    .cajaOpaca + .cajaOpaca {
        width: 45% !important;
        flex: 0 0 45%;
    }
    @media (max-width: 900px) {
        .cajaOpaca,
        .cajaOpaca + .cajaOpaca {
            width: 100% !important;
            flex: 1 1 100%;
        }
    }
</style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server" >
            <div class="fila-completa" id="titulo-caja2">
    <h2 class="titulo-form">REGISTRO TESORERIA</h2>
</div>
        
   <br />
        <br />
    <div class="contenedorCentro">
    <div class="cajaOpaca" >
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">REPORTE INGRESOS</h2>
        </div>
  
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>
        </table>
        <table class="bloque-form" width="100%">
            <tr>
               <td>
                    <asp:Label ID="lblEPS" runat="server" Text="Eps: *" CssClass="SeguFijoLabel" />
                   <asp:DropDownList ID="ddlEPS" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                </td>
                <td>
                     <asp:Label ID="lblArl" runat="server" Text="Arl: *" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlARL" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                 </td>
                <td>
                    <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                   <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                </td>
                </tr>
            <tr>
                <td>
                    <asp:Label ID="lblFechaPago" runat="server" Text="Fecha Pago: *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtFechaPago" runat="server" type="date"
                        CssClass="textBoxDatosIngreso" Width="100px" 
                        AutoPostBack="True" OnTextChanged="txtFechaPago_TextChanged" />
                </td>

              <td>
                    <asp:Label ID="lblValor" runat="server" Text="Valor *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtValor" AutoPostBack="True" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                    <asp:DropDownList ID="ddlValor" runat="server" CssClass="textBoxDatosIngreso" Width="100px" AutoPostBack="True" Visible="False" />
                </td>

                <td>
                    <asp:Label ID="lblRecibocaja" runat="server" Text="Recibo caja: *" CssClass="SeguFijoLabel" />
                     <asp:DropDownList ID="ddlRecibocaja" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                </td>
            </tr>
               <tr>
                   <td>&nbsp;</td>
               </tr>

               <tr>
                   <td colspan="2">
                       <asp:Button ID="btnGuardarCaja" runat="server" Text="Ingresar" CssClass="miBoton btnGuardarCaja" />
                   </td>
               </tr>
        </table>
    </div>
    
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja2">
            <h2 class="titulo-form">RESULTADOS INGRESO</h2>
        </div>
        
        <table id="bloque_form" runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblTotalLeidos" runat="server" Text="Recibo de Caja:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalLeidos" runat="server" CssClass="textBoxDatosIngreso" Width="80%" Enabled="false" />
                </td>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Valor en TESORERÍA:" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Width="80%" Enabled="false"  />
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                   <asp:Label ID="lblNumCargaError" runat="server" Text="Valor en HISPAGOS:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="80%" Enabled="false"  />
                </td>
        
                <td class="primeraColumna">
                   <asp:Label ID="lblNumPagCargaError" runat="server" Text="Diferencia:" CssClass="fijoLabel"  />
                </td>
                <td>
                    <asp:TextBox ID="txtNumPagCargaError" runat="server" CssClass="textBoxDatosIngreso" Width="80%" Enabled="false"  />
                </td>
            </tr>

            <tr>
                <td>&nbsp;</td>
            </tr>

            <tr>
                <td>&nbsp;</td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" />
                </td>
                <td>
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado"  Width="90%" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" />
                </td>
                <td>
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado"  Width="90%" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg"  />
                </td>
                <td>
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado"  Width="90%" />
                </td>
            </tr>
        </table>
    </div>
        </div>
    <br />
    <br />


<asp:HiddenField ID="hfConfirmado" runat="server" Value="0" />
<asp:HiddenField ID="hfJsonDetalle" runat="server" Value="" />

<div id="modalDiferencia" style="display:none; position:fixed; top:0; left:0; 
     width:100%; height:100%; background:rgba(0,0,0,0.65); z-index:9999; overflow-y:auto;">
  <div style="background:#fff; margin:4% auto; padding:0; width:92%; max-width:780px;
       border-radius:8px; box-shadow:0 8px 32px rgba(0,0,0,0.45); font-family:Arial,sans-serif;">

    <div style="background:#00CED1; color:#fff; padding:14px 20px; border-radius:8px 8px 0 0;
         display:flex; justify-content:space-between; align-items:center;">
      <span style="font-size:15px; font-weight:bold;">
        ⚠️ Diferencia detectada — Requiere confirmación de administrador
      </span>
      <span onclick="cerrarModal()" style="cursor:pointer; font-size:22px; line-height:1;">&times;</span>
    </div>

    <%-- Resumen valores --%>
    <div style="padding:14px 20px; background:#fdf3f2; border-bottom:1px solid #f5c6cb;">
      <table style="width:100%; font-size:13px; border-collapse:collapse;">
        <tr>
          <td style="padding:5px 10px; color:#555; width:25%;">Recibo de Caja:</td>
          <td style="padding:5px 10px; font-weight:bold;" id="mdlRecibo"></td>
          <td style="padding:5px 10px; color:#555; width:25%;">Valor digitado:</td>
          <td style="padding:5px 10px; font-weight:bold; color:#1565c0;" id="mdlValorDigitado"></td>
        </tr>
        <tr>
          <td style="padding:5px 10px; color:#555;">Total comprobante:</td>
          <td style="padding:5px 10px; font-weight:bold;" id="mdlTotalComprobante"></td>
          <td style="padding:5px 10px; color:#555;">Diferencia:</td>
          <td style="padding:5px 10px; font-weight:bold; color:#c0392b;" id="mdlDiferencia"></td>
        </tr>
      </table>
    </div>

    <%-- Tabla detalle incapacidades --%>
    <div style="padding:14px 20px;">
      <p style="font-size:13px; color:#444; margin:0 0 10px 0; font-weight:bold;">
        Detalle de incapacidades del comprobante:
      </p>
      <div style="overflow-x:auto; max-height:320px; overflow-y:auto;">
        <table style="width:100%; border-collapse:collapse; font-size:12px;">
          <thead style="position:sticky; top:0;">
            <tr style="background:#37474f; color:#fff;">
              <th style="padding:8px 10px; text-align:left; border:1px solid #ccc;">No. Radicación</th>
              <th style="padding:8px 10px; text-align:right; border:1px solid #ccc;">Valor Pagado</th>
              <th style="padding:8px 10px; text-align:right; border:1px solid #ccc;">Val. Incapacidad</th>
              <th style="padding:8px 10px; text-align:center; border:1px solid #ccc;">Nuevo Estado</th>
              <th style="padding:8px 10px; text-align:left; border:1px solid #ccc;">Motivo</th>
            </tr>
          </thead>
          <tbody id="mdlCuerpoTabla"></tbody>
          <tfoot>
            <tr style="background:#eceff1; font-weight:bold;">
              <td style="padding:8px 10px; border:1px solid #ccc;">TOTALES</td>
              <td style="padding:8px 10px; border:1px solid #ccc; text-align:right;" id="mdlTotalValapr"></td>
              <td colspan="3" style="padding:8px 10px; border:1px solid #ccc;"></td>
            </tr>
          </tfoot>
        </table>
      </div>
      <p style="font-size:11px; color:#888; margin:8px 0 0 0;">
        🟢 Verde = pasa a estado 7 u 11 &nbsp;|&nbsp; 🔴 Rojo = permanece en estado 14 (pendiente)
      </p>
    </div>
      <%-- Alerta cuando no hay combinación exacta --%>
<div id="mdlAlertaNoCombinacion" style="display:none; margin:0 20px 12px 20px;
     background:#fff3cd; border:1px solid #ffc107; border-radius:5px; padding:12px 16px;">
    <strong style="color:#856404;">⚠️ No es posible confirmar el guardado</strong><br/>
    <span style="font-size:13px; color:#533f03;">
        Ninguna combinación de incapacidades en estado 14 suma exactamente
        el valor digitado. Verifique el valor o contacte al área de radicación.
    </span>
</div>

    <div style="padding:14px 20px; text-align:right; border-top:1px solid #eee; 
         display:flex; justify-content:flex-end; gap:10px;">
      <button type="button" onclick="cerrarModal()"
              style="padding:9px 24px; background:#78909c; color:#fff; border:none;
                     border-radius:4px; cursor:pointer; font-size:13px;">
        ✖ Cancelar
      </button>
      <button type="button" id="btnConfirmarModal" onclick="confirmarYGuardar()"
              style="padding:9px 24px; background:#00CED1; color:#fff; border:none;
                     border-radius:4px; cursor:pointer; font-size:13px; font-weight:bold;">
        ✔ Acepto la diferencia — Confirmar y Guardar
      </button>
    </div>

  </div>
</div>

<script type="text/javascript">
    function abrirModal(datos) {
        document.getElementById('mdlAlertaNoCombinacion').style.display = 'none';
        var btn = document.getElementById('btnConfirmarModal');
        btn.disabled = false;
        btn.style.opacity = '1';
        btn.style.cursor = 'pointer';

        document.getElementById('mdlRecibo').innerText = datos.recibo;
        document.getElementById('mdlValorDigitado').innerText = formatNum(datos.valorDigitado);
        document.getElementById('mdlTotalComprobante').innerText = formatNum(datos.totalComprobante);
        document.getElementById('mdlDiferencia').innerText = formatNum(datos.diferencia);

        var tbody = document.getElementById('mdlCuerpoTabla');
        tbody.innerHTML = '';
        var totalValapr = 0;

        for (var i = 0; i < datos.detalle.length; i++) {
            var d = datos.detalle[i];
            totalValapr += d.valapr;
            var color = d.pasa ? '#e8f5e9' : '#ffebee';
            var colorTexto = d.pasa ? '#2e7d32' : '#c62828';
            var estadoTexto = d.pasa ? ('→ ' + d.nuevoEstado) : '⏳ Permanece en 14';
            var tr = '<tr style="background:' + color + ';">' +
                '<td style="padding:7px 10px; border:1px solid #ddd; color:' + colorTexto + '; font-weight:bold;">' + d.noRad + '</td>' +
                '<td style="padding:7px 10px; border:1px solid #ddd; text-align:right;">' + formatNum(d.valapr) + '</td>' +
                '<td style="padding:7px 10px; border:1px solid #ddd; text-align:right;">' + formatNum(d.valinc) + '</td>' +
                '<td style="padding:7px 10px; border:1px solid #ddd; text-align:center; color:' + colorTexto + '; font-weight:bold;">' + estadoTexto + '</td>' +
                '<td style="padding:7px 10px; border:1px solid #ddd; font-size:11px; color:#555;">' + d.motivo + '</td>' +
                '</tr>';
            tbody.innerHTML += tr;
        }

        document.getElementById('mdlTotalValapr').innerText = formatNum(totalValapr);
        document.getElementById('modalDiferencia').style.display = 'block';
    }

    function cerrarModal() {
        document.getElementById('modalDiferencia').style.display = 'none';
        document.getElementById('<%= hfConfirmado.ClientID %>').value = '0';
    }

    function confirmarYGuardar() {
        document.getElementById('modalDiferencia').style.display = 'none';
        document.getElementById('<%= hfConfirmado.ClientID %>').value = '1';
        // Dispara el postback del botón guardar
        document.getElementById('<%= btnGuardarCaja.ClientID %>').click();
    }

    function formatNum(n) {
        if (n === undefined || n === null) return '0.00';
        return parseFloat(n).toLocaleString('es-CO', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
    }
</script>

</asp:Content>