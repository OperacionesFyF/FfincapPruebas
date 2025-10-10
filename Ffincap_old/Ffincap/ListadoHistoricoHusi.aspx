<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoHistoricoHusi.aspx.vb" Inherits="Ffincap.ListadoHistoricoHusi" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css" />
    </script>
    <style type="text/css">
    .form-container {
        max-width: 800px;
        margin: 0 auto;
        padding: 20px;
        background-color: #fff;
        border-radius: 12px;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.1);
    }
    .form-actions{
         display: flex;         
     flex-wrap: wrap;        
     gap: 15px;               
     margin-bottom: 15px;     
     width: 50%;              
     justify-content: center; 
     margin-left: auto;       
     margin-right: auto;    
    }
    .form-row {
    display: flex;         
    flex-wrap: wrap;        
    gap: 15px;               
    margin-bottom: 15px;     
    width: 70%;              
    justify-content: center; 
    margin-left: auto;       
    margin-right: auto;      
}
    .form-group {
        flex: 1;
        min-width: 200px;
        display: flex;
        flex-direction: column;
    }
    .SeguTextBoxIngresoDatos {
        width: 100%;
        padding: 10px;
        font-size: 14px;
        border-radius: 8px;
        border: 1px solid #ccc;
        background-color: #f9f9f9;
        box-shadow: 0 2px 5px rgba(0, 0, 0, 0.05);
        transition: all 0.3s ease;
    }
    .SeguTextBoxIngresoDatos:focus {
        border-color: #007bff;
        box-shadow: 0 0 8px rgba(0, 123, 255, 0.2);
        outline: none;
    }
    .SeguFijoLabel {
        font-size: 14px;
        font-weight: 600;
        color: #333;
        margin-bottom: 5px;
    }
    .btn {
        padding: 10px 20px;
        background-color: #007bff;
        color: #fff;
        font-size: 14px;
        font-weight: bold;
        border-radius: 6px;
        border: none;
        cursor: pointer;
        transition: background-color 0.3s ease;
        margin-top: 25px;
    }
    .btn:hover {
        background-color: #0056b3;
    }
    .resultados {
        font-size: 16px;
        margin-top: 20px;
        font-weight: bold;
        color: #333;
    }
    .resultado-item {
        margin-bottom: 5px;
    }
    .btn-exportar {
    background-color: #094293; 
    border: none;
    color: white;
    padding: 12px 25px;
    font-size: 16px;
    border-radius: 8px;
    cursor: pointer;
    box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
    transition: background-color 0.3s ease, transform 0.2s ease;
}
.btn-exportar:hover {
    background-color: #218838;
    transform: scale(1.05);
}
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%">
        <tr>
            <td>
                <div class="form-row" >
                     <div class="form-group">
                         <asp:Label ID="lblano" runat="server" Text="Año Recepcion:" CssClass="SeguFijoLabel" />
                         <asp:TextBox ID="txtano" runat="server" TextMode="Number" CssClass="textBoxDatosIngreso" />
                    </div>
                    <div class="form-group">
                        <asp:Label ID="lblBusFecIniRango" runat="server" Text="Fecha inicio Rango Pago:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtBusFecIniRango" runat="server" TextMode="Date" CssClass="textBoxDatosIngreso"  />
                    </div>
                    <div class="form-group">
                        <asp:Label ID="lblBusFecFFRango" runat="server" Text="Fecha final Rango Pago:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtBusFecFFRango" runat="server" TextMode="Date" CssClass="textBoxDatosIngreso" />
                    </div>
                </div>
                 <div class="form-row" >
      <div class="form-group">
          <asp:Label ID="lblanoA" runat="server" Text="Perido plantilla:" CssClass="SeguFijoLabel" />
          <asp:TextBox ID="txtanoA" runat="server" TextMode="Number" CssClass="textBoxDatosIngreso" />
     </div>
     <div class="form-group">
         <asp:Label ID="lblBusFecIniRangoA" runat="server" Text="Fecha inicio Acumulado :" CssClass="SeguFijoLabel" />
         <asp:TextBox ID="txtBusFecIniRangoA" runat="server" TextMode="Date" CssClass="textBoxDatosIngreso"  />
     </div>
     <div class="form-group">
         <asp:Label ID="lblBusFecFFRangoA" runat="server" Text="Fecha fin Acumulado:" CssClass="SeguFijoLabel" />
         <asp:TextBox ID="txtBusFecFFRangoA" runat="server" TextMode="Date" CssClass="textBoxDatosIngreso" />
     </div>
 </div>
                <div id="trFiltros" class="form-row" >
                    <div class="form-group">
                        <asp:Label ID="lblBusNumRad" runat="server" Text="Núm rad:" CssClass="SeguFijoLabel " />
                        <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" />
                    </div>
                    <div class="form-group">
                        <asp:Label ID="lblBusNumIdent" runat="server" Text="Cédula:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" />
                    </div>
                    <div class="form-group">
                        <asp:Label ID="lblRchusi" runat="server" Text="RC Husi:" CssClass="SeguFijoLabel" />
                        <asp:TextBox ID="txtRchusi" runat="server" CssClass="textBoxDatosIngreso" />
                    </div>
                    <div class="form-group">
                        <asp:Label ID="lblBusFecFF" runat="server" Text="Sec Kactus:" CssClass="SeguFijoLabel"/>
                        <asp:TextBox ID="txtBusFecFF" runat="server" CssClass="textBoxDatosIngreso" />
                    </div>
                   <div class="form-group">
                        <asp:Label ID="lblContingencia" runat="server" Text="Contingencia:" CssClass="SeguFijoLabel" />
                        <asp:DropDownList ID="txtContingencia" runat="server" CssClass="dropdownOpciones">
                            <asp:ListItem Text="" Value="" />
                            <asp:ListItem Text="General" Value="General" />
                            <asp:ListItem Text="Accidente de tránsito" Value="Accidente de tránsito" />
                            <asp:ListItem Text="Maternidad" Value="Maternidad" />
                            <asp:ListItem Text="Enfermedad profesional" Value="Enfermedad profesional" />
                            <asp:ListItem Text="Paternidad" Value="Paternidad" />
                        </asp:DropDownList>
                    </div>
                    <div class="form-group">
                        <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha inicio:" CssClass="SeguFijoLabel"/>
                        <asp:TextBox ID="txtBusFecIni" runat="server" TextMode="Date" CssClass="textBoxDatosIngreso" />
                    </div>
                    <div class="form-group">
                        <asp:Label ID="lblEstado" runat="server" Text="Estado:" CssClass="SeguFijoLabel" />
                        <asp:DropDownList ID="txtEstadoCargue" runat="server" CssClass="dropdownOpciones">
                             <asp:ListItem Text="" Value="" />
                            <asp:ListItem Text="PAGADA" Value="1" />
                            <asp:ListItem Text="CXC" Value="2" />
                            <asp:ListItem Text="CASTIGADA" Value="3" />
                            <asp:ListItem Text="GASTO" Value="4" />
                            <asp:ListItem Text="CXC PAGO PARCIAL" Value="5" />    
                            <asp:ListItem Text="DP" Value="6" />  
                        </asp:DropDownList>
                    </div>
                </div>
                <div class="form-actions">
                    <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
                </div>
                <div class="form-row">
                        <asp:Label ID="lblValorInc" runat="server" CssClass="SeguFijoLabel" Text="CXC: "  Visible="true"/>
                        <asp:Label ID="lblValor" runat="server" CssClass="SeguFijoLabel"  Visible="true"/>
                         <asp:Label ID="lblValordD" runat="server" CssClass="SeguFijoLabel" Text="Valor contable: "  Visible="true"/>
                        <asp:Label ID="lblValord" runat="server" CssClass="SeguFijoLabel"  Visible="true"/>
                        <asp:Label ID="lblValorAp" runat="server" CssClass="SeguFijoLabel" Text="valor pagado eps_rc: "  Visible="true"/>
                        <asp:Label ID="lblValorAprob" runat="server" CssClass="SeguFijoLabel"  Visible="true"/>
                    </div>
                         <div class="form-row">
                            <asp:Label ID="lblCant" runat="server" CssClass="SeguFijoLabel" Text="cantidad incapacidades: " Visible="true" />
                            <asp:Label ID="lblCantidad" runat="server" CssClass="SeguFijoLabel"  Visible="true"/>                  
                            <asp:Label ID="lblMayores" runat="server" CssClass="SeguFijoLabel" Text="mayores valores: " Visible="true" />
                            <asp:Label ID="lblMayoresC" runat="server" CssClass="SeguFijoLabel"  Visible="true"/>  
                            <asp:Label ID="lblMenores" runat="server" CssClass="SeguFijoLabel" Text="menores valores: " Visible="true" />
                            <asp:Label ID="lblMenoresC" runat="server" CssClass="SeguFijoLabel"  Visible="true"/>
                            <asp:Label ID="lblDoblesP2" runat="server" CssClass="SeguFijoLabel" Text="Dobles pagos: " Visible="true" />
                            <asp:Label ID="lblDoblesP" runat="server" CssClass="SeguFijoLabel"  Visible="true"/>
                          </div>           
                <div class="form-row">
                    <asp:Label ID="lblRcR" runat="server" CssClass="SeguFijoLabel" Text="Recibo Caja reportado Cartera: "  Visible="false"/>
                    <asp:Label ID="lblRcRR" runat="server" CssClass="SeguFijoLabel" Visible="false"/>
                    <asp:Label ID="lblRcT" runat="server" CssClass="SeguFijoLabel" Text="Valor recibo caja aplicado: " Visible="false"/>
                    <asp:Label ID="lblRcTT" runat="server" CssClass="SeguFijoLabel" Visible="false"/>
                    <asp:Label ID="lblDifere" runat="server" CssClass="SeguFijoLabel" Text="Diferencia por aplicar" Visible="false"/>
                    <asp:Label ID="lblDiferee" runat="server" CssClass="SeguFijoLabel" Visible="false"/>
                </div>
                <table style="width:100%; margin-top:10px;">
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
                <div style="text-align: center; margin-top: 20px;">
    <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CssClass="Grilla"
        CellPadding="4" ForeColor="#333333" GridLines="None" ShowFooter="True" PageSize="14"
        Width="70%" AllowPaging="True" AllowSorting="true"
        OnPageIndexChanging="grdConfi_PageIndexChanging"
        DataKeyNames="SECUENCIAL_KACTUS,NO_RADICACION">
        <AlternatingRowStyle CssClass="alt" />
        <Columns>
            <asp:BoundField DataField="NO_RADICACION" HeaderText="NO_RADICACION" Visible="False" />
            <asp:BoundField DataField="NO_RADICACION" HeaderText="Número radicación" />
            <asp:BoundField DataField="SECUENCIAL_KACTUS" HeaderText="Sec Kactus" />
            <asp:BoundField DataField="NO_IDENTIFICACION" HeaderText="Identificación" />
            <asp:BoundField DataField="EPS" HeaderText="Entidad" />
            <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="Fecha inicio" DataFormatString="{0:dd/MM/yyyy}" />
            <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="Fecha fin" DataFormatString="{0:dd/MM/yyyy}" />
            <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="Días" />
            <asp:BoundField DataField="CONTINGENCIA" HeaderText="Contingencia" />
            <asp:BoundField DataField="ESTADO_FINAL_PROCESO" HeaderText="Estado incapacidad" />
            <asp:BoundField DataField="RC_HUSI" HeaderText="Rc Husi" />
            <asp:BoundField DataField="VALOR_CONTABILIDAD" HeaderText="Valor Contable" />
            <asp:BoundField DataField="VALOR_APROBADO" HeaderText="Valor Aprobado" />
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

</asp:Content>
