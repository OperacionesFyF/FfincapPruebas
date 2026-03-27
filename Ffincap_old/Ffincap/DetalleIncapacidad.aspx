<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="DetalleIncapacidad.aspx.vb" Inherits="Ffincap.DetalleIncapacida" EnableEventValidation="false" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>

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
            <h2 class="titulo-form">&nbsp;INCAPACIDAD</h2>
        </div>
        <hr />

        <asp:Table runat="server" Width="100%" CssClass="TablaConEspacio">
    <%-- Fila de errores --%>
    <asp:TableRow>
        <asp:TableCell Width="10%"></asp:TableCell>
        <asp:TableCell Width="10%">
            <asp:Label ID="errorNumRadicado" runat="server" CssClass="mensajeError" ClientIDMode="Static" />
        </asp:TableCell>
        <asp:TableCell Width="10%"></asp:TableCell>
        <asp:TableCell Width="10%">
            <asp:Label ID="errorDiagnostico" runat="server" CssClass="mensajeError" ClientIDMode="Static" />
        </asp:TableCell>
        <asp:TableCell Width="10%"></asp:TableCell>
        <asp:TableCell Width="10%">
            <asp:Label ID="errorNumIdenMedico" runat="server" CssClass="mensajeError" ClientIDMode="Static" />
        </asp:TableCell>
    </asp:TableRow>


    <asp:TableRow>
        <asp:TableCell>
            <asp:Label ID="lblNit" runat="server" Text="Nit:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtNit" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>

        <asp:TableCell>
            <asp:Label ID="lblIdentificacion" runat="server" Text="Número Identificación:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtIdentificacion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblNomMedico" runat="server" Text="Número Incapacidad:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtNomMedico" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
    </asp:TableRow>
    <asp:TableRow>
        <asp:TableCell>
            <asp:Label ID="lblfecRecepcion" runat="server" Text="Fecha Recepción:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtfecRecepcion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False"   Format="yyyy-MM-dd"/>
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblFecInicio" runat="server" Text="Fecha Inicio:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtFecInicio" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False"  Format="yyyy-MM-dd" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblFecFin" runat="server" Text="Fecha Fin:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtFecFin" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False"  Format="yyyy-MM-dd" />
        </asp:TableCell>
    </asp:TableRow>
    <asp:TableRow>
        <asp:TableCell>
            <asp:Label ID="lblDiasIncap" runat="server" Text="Días Incapacidad:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtDiasIncap" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblNombre" runat="server" Text="Nombre:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtNombre" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblEps" runat="server" Text="EPS:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtEps" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
    </asp:TableRow>
    <asp:TableRow>
        <asp:TableCell>
            <asp:Label ID="lblArl" runat="server" Text="ARL:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtArl" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblContingencia" runat="server" Text="Contingencia:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtContingencia" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblDiagnostico" runat="server" Text="Diagnóstico:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtDiagnostico" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
    </asp:TableRow>
    <asp:TableRow>
        <asp:TableCell>
            <asp:Label ID="lblDevolucion" runat="server" Text="Causal Devolucion:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtDevolucion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblEstado" runat="server" Text="Estado:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtEstado" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblFecCausacion" runat="server" Text="Fecha Causación:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtFecCausacion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
    </asp:TableRow>
    <asp:TableRow>
        <asp:TableCell>
            <asp:Label ID="lblValorIncapacidad" runat="server" Text="Valor Incapacidad:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtValorIncapacidad" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblDiasRec" runat="server" Text="Días Reconocidos Total:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtDiasRec" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblValorPag" runat="server" Text="Valor Pagado Total:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtValorPag" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
    </asp:TableRow>
    <asp:TableRow>
        <asp:TableCell>
            <asp:Label ID="lblFecPag" runat="server" Text="Fecha Pago:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtFecPag" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False"  Format="yyyy-MM-dd"/>
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblRecibo" runat="server" Text="Recibo de Caja:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtRecibo" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblDescripcion" runat="server" Text="Observaciones:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtDescripcion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        </asp:TableRow>
    <asp:TableRow>
               <asp:TableCell>
           <asp:Label ID="lblEntidad" runat="server" Text="Entidad Pago:" CssClass="SeguFijoLabel" />
       </asp:TableCell>
       <asp:TableCell>
           <asp:TextBox ID="txtEntidad" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
       </asp:TableCell>
    </asp:TableRow>

    <%-- Fila de errores finales --%>
    <asp:TableRow>
        <asp:TableCell></asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="errorNit" runat="server" CssClass="mensajeError" ClientIDMode="Static" />
        </asp:TableCell>
        <asp:TableCell></asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="errorEps" runat="server" CssClass="mensajeError" ClientIDMode="Static" />
        </asp:TableCell>
        <asp:TableCell></asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="errorNomMedico" runat="server" CssClass="mensajeError" ClientIDMode="Static" />
        </asp:TableCell>
    </asp:TableRow>
</asp:Table>
<div >
    <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar" />
</div>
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

                <div style="text-align:center; padding: 20px;">
    <asp:Button ID="Button1" runat="server" Text="📄 Descargar PDF" CssClass="BotonModerno" OnClick="btnDescargarPDF_Click" Visible="false" />
    <asp:Button ID="btnSubirPDF" runat="server" Text="⬆️ Subir PDF" CssClass="BotonModernoSecundario" Visible="false" OnClick="btnSubirPDF_Click" />
</div>

<div style="text-align:center; padding: 20px;" runat="server" id="divUploadControls" visible="false" class="DivUploadElegante">
    <asp:FileUpload ID="fuPDF" runat="server" CssClass="FileUploadElegante" />
    <br />
    <asp:Button ID="btnConfirmarSubida" runat="server" Text="✅ Confirmar Subida" CssClass="BotonModerno" OnClick="btnConfirmarSubida_Click" />
</div>

    </div>
    </div>
</asp:Content>

