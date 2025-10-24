<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="IncapacidadesHusi.aspx.vb" Inherits="Ffincap.IncapacidadesHusi" EnableEventValidation="false" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>
    <style type="text/css">
        .auto-style4 {
            width: 105px;
            font-family: Arial;
            font-weight: bold;
            font-size: 11px;
            color: #000000;
        }
        .auto-style5 {
            width: 105px;
            font-size: 11px;
        }
        .auto-style6 {
            font-size: 11px;
        }
       .modern-grid {
        border-radius: 12px;
        overflow: hidden;
       background-color: #e9ecef;
        margin-top: 20px;
        width: 80%; 
<a href="CargaContabilidad.aspx.designer.vb">CargaContabilidad.aspx.designer.vb</a>
    }
    .modern-grid th {
        background-color: #343a40;
        color: white;
        text-align: center;
        padding: 12px;
    }
    .modern-grid td {
        text-align: center;
        padding: 10px;
        vertical-align: middle;
    }
    .modern-grid tr:nth-child(even) {
        background-color: #f8f9fa;
    }
    .modern-grid tr:hover {
        background-color: #e9ecef;
    }
   .modern-grid {
    margin-left: auto;
    margin-right: auto;
    width: auto; 
}

   .modern-grids {
    width: 100%;
    border-collapse: collapse;
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    box-shadow: 0 2px 8px rgba(0,0,0,0.1);
    background: #fff;
    border-radius: 8px;
    overflow: hidden;
}
.modern-grids th, .modern-grids td {
    padding: 12px 16px;
    text-align: left;
    border-bottom: 1px solid #e0e0e0;
}
.modern-grids th {
    background-color: #4a90e2;
    color: white;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.05em;
}
.modern-grids tr:hover {
    background-color: #f5faff;
    cursor: pointer;
}

.modern-grids tr:last-child td {
    border-bottom: none;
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

        .miBoton {
                 background-color: #c0392b;
        }
        #gridContainer {
  display: flex;
  justify-content: center;
  width: 100%;
}

#gridContainer .modern-grids {
  width: auto;  
  min-width: 70%; 
  max-width: 75%;
}

    </style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="SegundaCajaOpaca" style="margin-left: auto; margin-right: auto;">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">HISTORICO&nbsp;INCAPACIDADES HUSI</h2>
        </div> 
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumRadicado" runat="server" Text="Número radicado: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumRadicado" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblSecuencialK" runat="server" Text="Secuencial Kactus: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumKactus" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False"/>
                </td>
                <td class="auto-style4" width="13%">
                    <asp:Label ID="lblEps" runat="server" Text="Entidad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtEps" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumIdentificacion" runat="server" Text="Núm. identificación: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumIdentificacion" runat="server" CssClass="SeguTextBoxIngresoDatos"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNombre" runat="server" Text="Nombre:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNombre" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="auto-style5" width="13%">
                    <asp:Label ID="lblAnoRecepcion" runat="server" Text="Año Recepcion:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtAnoRecepcion" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>
            
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecInicia" runat="server" Text="Fecha inicia:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecInicia" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFinal" runat="server" Text="Fecha final:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFinal" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiasInc" runat="server" Text="Dias incapacidad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDiasInc" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNoIncapacidad" runat="server" Text="Número radicac. EPS: " CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNoIncapacidad" runat="server"  CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="auto-style4" width="13%">
                    <asp:Label ID="lblTipoIncapacidad" runat="server" Text="Prorroga: " CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtTipoIncapacidad" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblContingencia" runat="server" Text="Contingencia:" CssClass="SeguFijoLabel"  />
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtContingencia" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblValIncap" runat="server" Text="Valor RH libro:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtValIncap" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblValAjuste" runat="server" Text="Valor Ajuste:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtValAjuste" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                </td>
                        <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiasRec" runat="server" Text="Dias Reconcidos:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDiasRec" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                </td>
            </tr>
            <tr >
             
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblValAprobado" runat="server" Text="Valor Pagado EPS:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtValAprobado" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecPagoConta" runat="server" Text="Fec Pag Contab: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecPagoConta" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="false" />
                </td>
               <td class="primeraColumna" width="13%">
                     <asp:Label ID="lblRCHusi" runat="server" Text="RC: " CssClass="SeguFijoLabel"/>
                 </td>
                 <td width="21%" >                 
                     <asp:TextBox ID="txtRCHusi" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                 </td>
            </tr>
            <tr >
                 
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDifpagado" runat="server" Text="Dif Valor Pagado:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDifpagado" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTramiteHusi" runat="server" Text="Estado Husi: *" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtTramiteHusi" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="false" />
                </td>
                 <td class="primeraColumna" width="13%">
                        <asp:Label ID="lblTramiteFyF" runat="server" Text="Estado FyF: *" CssClass="SeguFijoLabel"/>
                    </td>
                    <td width="21%">
                        <asp:TextBox ID="txtTramiteFyF" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="false" />
                    </td>
                 
                        </tr>
                            <tr>
                 
                    <td class="primeraColumna" width="13%">
                        <asp:Label ID="lblObservacion" runat="server" Text="Observaciones: " CssClass="SeguFijoLabel" />
                    </td>
                    <td width="21%" >
                        <asp:TextBox ID="txtObservacion" runat="server" CssClass="SeguTextBoxIngresoDatos" />
                    </td>

                    <td class="primeraColumna" width="13%">
                        <asp:Label ID="lblValorContabilida" runat="server" Text="Valor contabilidad: *" CssClass="SeguFijoLabel" />
                    </td>
                    <td width="21%">
                        <asp:TextBox ID="txtValorContabilida" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="false" />
                    </td>
                      <td class="primeraColumna" width="13%">
                      <asp:Label ID="lblValorAplicar" runat="server" Text="Valor por aplicar *" CssClass="SeguFijoLabel" />
                  </td>
                  <td width="21%">
                      <asp:TextBox ID="txtValorAplicar" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="false" />
                  </td>
                
                </tr>

             <tr >
        <td class="primeraColumna" width="13%">
        <asp:Label ID="lblDifContabilidad" runat="server" Text="Diferencia Contabilidad y EPS: *" CssClass="SeguFijoLabel" />
    </td>
    <td width="21%">
        <asp:TextBox ID="txtDifContabilidad" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="false" />
    </td>
      
             </tr>
                            <tr>
                    <td colspan="6" style="text-align:center; padding: 20px;">
                        <asp:LinkButton ID="Button1" runat="server" CssClass="BotonModerno" OnClick="btnDescargarPDF_Click">
                            <i class="fas fa-file-pdf"></i> Descargar PDF
                        </asp:LinkButton>
                    </td>
                </tr>
          <tr>
     <td colspan="2">
        
        <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton" OnClientClick="history.back(); return false;" />

     </td>
 </tr>

 
            <tr>
                <td>
                    <asp:HiddenField ID="hdfNumRad" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNumRadicado" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfEstadoIncapacidad" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNitSesion" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNombreGestion" runat="server" Value="0" />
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

 <div id="otrosRadicadosContainer" runat="server" class="d-flex justify-content-center w-100 flex-column align-items-center" visible="false">
    <br />
    <div id="toggleOtrosRadicadosContainer" style="cursor: pointer;" onclick="toggleOtrosRadicados()">
        <h1 class="titulo-moderno">
            OTROS RADICADOS RELACIONADOS
            <span id="toggleOtrosRadicadosIcon" style="font-size: 20px;">▼</span>
        </h1>
    </div>
    <br />
    <div id="gridOtrosRadicadosContainer">
        <asp:GridView 
            ID="GridView1" 
            runat="server" 
            CssClass="table modern-grids" 
            AutoGenerateColumns="False" 
            ShowFooter="True"
            OnRowDataBound="GridView1_RowDataBound"
            EmptyDataText="No se encontraron otros radicados."
            style="width: auto; margin: 0 auto;">
            <Columns>
                <asp:BoundField DataField="EPS" HeaderText="EPS" />
                <asp:BoundField DataField="ANO_RECEPCION" HeaderText="Año Recepción" />
                <asp:BoundField DataField="NO_RADICACION" HeaderText="No. Radicación" />
                <asp:BoundField DataField="SECUENCIAL_KACTUS" HeaderText="Secuencial Kactus" />
                <asp:BoundField DataField="DIAS_RECONOCIDOS" HeaderText="Días Reconocidos" />
                <asp:BoundField DataField="VALOR_APROBADO" HeaderText="Valor Aprobado" DataFormatString="{0:N0}" HtmlEncode="False" />
                <asp:BoundField DataField="FECHA_PAGO_CONTABILIZACIÓN" HeaderText="Fecha Pago/Contabilización" />
                <asp:BoundField DataField="RC_HUSI" HeaderText="RC HUSI" />
                <asp:BoundField DataField="DIF_VALOR_EPS_HUSI" HeaderText="Dif. EPS vs HUSI" DataFormatString="{0:N0}" HtmlEncode="False" />
            </Columns>
        </asp:GridView>
    </div>
</div>


<script type="text/javascript">
    function toggleOtrosRadicados() {
        var grid = document.getElementById("gridOtrosRadicadosContainer");
        var icon = document.getElementById("toggleOtrosRadicadosIcon");

        if (grid.style.display === "none") {
            grid.style.display = "block";
            icon.textContent = "▼";
        } else {
            grid.style.display = "none";
            icon.textContent = "►";
        }
    }
</script>



<asp:Panel ID="panelPagosEps" runat="server" Visible="false">
    <div class="d-flex justify-content-center w-100 flex-column align-items-center">
        <br />
        <div id="toggleDetalleContainer" style="cursor: pointer;" onclick="toggleDetalle()">
            <h1 class="titulo-moderno">
                PAGOS EPS 
                <span id="toggleDetalleIcon" style="font-size: 20px;">▼</span>
            </h1>
        </div>
        <br />
        <div id="gridDetalleContainer">
            <asp:GridView 
                ID="gvhispagos" 
                runat="server" 
                AutoGenerateColumns="false" 
                CssClass="table modern-grids" 
                EmptyDataText ="No se encontraron pagos"
                style="width: auto; margin: 0 auto;">
                <Columns>         
                    <asp:BoundField DataField="NUMRAD" HeaderText="No Incapacidad" />
                    <asp:BoundField DataField="NUMDIAREC" HeaderText="Días Reconocidos" />
                    <asp:BoundField DataField="OBSERV" HeaderText="Observaciones" />
                    <asp:BoundField DataField="NUMCOMPAG" HeaderText="Comprobante Pago" />
                    <asp:BoundField DataField="FECPAG" HeaderText="Fecha pago" DataFormatString="{0:dd/MM/yyyy}" HtmlEncode="False" />
                    <asp:BoundField DataField="VALAPR" HeaderText="Valor pagado" />
                </Columns>
            </asp:GridView>
        </div>
    </div>
</asp:Panel>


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
</script>

<div class="d-flex justify-content-center w-100 flex-column align-items-center">
    <br />
    <div id="toggleContainer" style="cursor: pointer;" onclick="toggleGrid()">
        <h1 class="titulo-moderno">
            CONTABILIZACION DE INCAPACIDADES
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
    OnRowDataBound="gvContabilidad_RowDataBound"
    EmptyDataText="No se encontraron registros contables."
    style="margin: 0 auto; width: auto;">

            <Columns>
                <asp:BoundField DataField="CONCEPTO" HeaderText="Concepto" />
                <asp:BoundField DataField="NOMBRE_CONCEPTO" HeaderText="Nombre Concepto" />
                <asp:BoundField DataField="CANTIDAD" HeaderText="Cantidad" />
                <asp:BoundField DataField="VALOR" HeaderText="Valor" DataFormatString="{0:N0}" />
                <asp:BoundField DataField="OBSERVACIONES" HeaderText="Observaciones" />
                <asp:BoundField DataField="FECHA_ACUMULA" HeaderText="Fecha Acumula" DataFormatString="{0:dd/MM/yyyy}" />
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


</asp:Content>

