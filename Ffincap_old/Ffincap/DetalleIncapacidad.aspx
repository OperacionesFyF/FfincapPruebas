<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="DetalleIncapacidad.aspx.vb" Inherits="Ffincap.DetalleIncapacida" EnableEventValidation="false" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
  <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>

  <style type="text/css">

    .celda-label
   {
    padding-right: 10px;
}
    .TablaConEspacio tr > td
    {
    padding-top: 5px;
    padding-bottom: 5px;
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
            <asp:Label ID="lblDiasRec" runat="server" Text="Días Reconocidos:" CssClass="SeguFijoLabel" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:TextBox ID="txtDiasRec" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
        </asp:TableCell>
        <asp:TableCell>
            <asp:Label ID="lblValorPag" runat="server" Text="Valor Pagado:" CssClass="SeguFijoLabel" />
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

        <br />
<div >
    <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar" />
</div>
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

