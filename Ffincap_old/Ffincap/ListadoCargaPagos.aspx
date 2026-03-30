<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoCargaPagos.aspx.vb" Inherits="Ffincap.ListadoCargaPagos" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
    <style type="text/css">
        .modal {
          display: none;
          position: fixed;
          top: 0;
          left: 0;
          width: 100%;
          height: 100%;
          background-color: rgba(0, 0, 0, 0.7);
          z-index: 1000;
        }
        .nowrap-text {
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            max-width: 200px; 
        }
        .modal-content {
          background-color: #fff;
          position: absolute;
          top: 50%;
          left: 50%;
          transform: translate(-50%, -50%);
          padding: 20px;
          border-radius: 5px;
          box-shadow: 0px 0px 10px rgba(0, 0, 0, 0.5);
        }
        .modal-content .close {
          display: none;
        }
    </style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%" >
        <tr width="50%">
            <td align="center">
                <asp:Label ID="lblBusNumRad" runat="server" Text="Núm radicado: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />           
                <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha inicio: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Label ID="lblEstado" runat="server" Text="estado: *" CssClass="SeguFijoLabel" />
                <asp:DropDownList ID="ddlEstado" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                 <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                 <asp:Label ID="lblentidad" runat="server" Text="Entidad: *" CssClass="SeguFijoLabel" />
                <asp:DropDownList ID="ddlentidad" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>         
           
        </tr>
        <tr>
            <td align="center"> 
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla" DataKeyNames="ID,NO_RADICACION" 
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="17" Width="50%" AllowPaging="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="ID" HeaderText="ID" SortExpression="ID" Visible="False" />
                        <asp:BoundField DataField="NIT" HeaderText="Nit">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NO_RADICACION" HeaderText="Número radicado">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Número identificación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_INICIO" HeaderText="Fecha inicio" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_FIN" HeaderText="Fecha fin" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="DIAS_RECONOCIDOS" HeaderText="Días Rec">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NO_AUTORIZADOR" HeaderText="Num autorizador">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALOR_PAGADO" HeaderText="Valor pagado">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_PAGO" HeaderText="Fecha pago" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="OBSERVACION_EPS_ARL" HeaderText="Observación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="RC_NO_COMPROBANTE_PAGO" HeaderText="Comprobante pago">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center"  />
                        </asp:BoundField>
                           <asp:BoundField DataField="ORIGEN_ENFERMEDAD" HeaderText="Origen">
                           <HeaderStyle HorizontalAlign="Center" />
                           <ItemStyle HorizontalAlign="Center"  />
                       </asp:BoundField>
                   <asp:BoundField DataField="ESTADO_CARGA" HeaderText="Estado carga">
                    <HeaderStyle HorizontalAlign="Center" />
                    <ItemStyle HorizontalAlign="Center" CssClass="nowrap-text" />
                </asp:BoundField>
                        <asp:TemplateField HeaderText="Selec">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttCorregirFechas" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCorregirFechas_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                         <asp:TemplateField HeaderText="Nit">
                         <ItemTemplate>
                             <asp:ImageButton ID="imgbttCambiarNit" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                 ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCambiarNit_Click"  />
                         </ItemTemplate>
                         <HeaderStyle HorizontalAlign="Center"/>
                         <ItemStyle HorizontalAlign="Center" />
                     </asp:TemplateField> 
                         <asp:TemplateField HeaderText="Crear">
                             <ItemTemplate>
                                 <asp:ImageButton ID="imgbttCrearIncapacidad_Click" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                     ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCrearIncapacidad_Click"  />
                             </ItemTemplate>
                             <HeaderStyle HorizontalAlign="Center"/>
                             <ItemStyle HorizontalAlign="Center" />
                         </asp:TemplateField> 
                        <asp:TemplateField HeaderText="Cargar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttCargar" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCargar_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                        <asp:TemplateField HeaderText="Eliminar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttEliminar" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttEliminar_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                        <asp:TemplateField HeaderText="Asociar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttAsociar" runat="server" AlternateText="Asociar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Asociar radicación" Height="15px" OnClick="imgbttAsociar_Click" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                        <asp:BoundField DataField="RC_NO_COMPROBANTE_PAGO" HeaderText="Num comprobante pago" Visible="False" />
                        <asp:BoundField DataField="OBSERVACION_EPS_ARL" HeaderText="Observacion" Visible="False" />
                    </Columns>
                    <FooterStyle CssClass="footer" />
                    <HeaderStyle HorizontalAlign="Center" />
                    <PagerStyle CssClass="pgr"/>
                    <RowStyle HorizontalAlign="Left" />
                </asp:GridView>

            </td>
        </tr>
        <tr>
            <td colspan="3" style="text-align: center;">
                <asp:Button ID="btnCargar" runat="server" Text="Cargar" CssClass="miBoton btnRegistrar"/>
                <asp:Button ID="btnActualizar" runat="server" Text="Actualizar" CssClass="miBoton btnRegistrar" style="background: #1AAD00;" />
                <asp:Button ID="btnDescargarExcel" runat="server" Text="Excel" CssClass="miBoton btnRegistrar " OnClick="btnDescargarExcel_Click"  />
            </td>
         </tr>
  <tr>
    <td align="center" style="padding:10px;">
        <div style="
            display: inline-block;
            background-color: #ffffff;
            border: 1px solid #d0d0d0;
            border-radius: 10px;
            padding: 12px 24px;
            box-shadow: 0 2px 6px rgba(0,0,0,0.08);
            min-width: 400px;
            text-align: left;
        ">
            <asp:Label ID="lblResumen" runat="server" style="font-weight:bold;" />
        </div>
    </td>
</tr>
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="25px" Visible="false" />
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
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td>
                <asp:HiddenField ID="hdfId" runat="server" Value="0" />
                <asp:HiddenField ID="hdfNumRadicado" runat="server" Value="0" />
                <asp:HiddenField ID="hdfNumIdentificacion" runat="server" Value="0" />
                <asp:HiddenField ID="hdfFecInicio" runat="server" Value="0" />
                <asp:HiddenField ID="hdfNit" runat="server" Value="0" />
                <asp:HiddenField ID="hdfAccionModal" runat="server" />
                <asp:HiddenField ID="hdfReciboTesoreria" runat="server" Value="" />
                <asp:HiddenField ID="hdfObservacion" runat="server" Value="" />
            </td>
        </tr>
    </table>
    <div id="myModal" class="modal" style="display: none;" runat="server">
        <div class="modal-content">
            <h2 id="tituloModal" style="text-align: center;" runat="server"></h2>
            &nbsp;
            <hr class="hrModal"/>
            <br />
            <div id="textoContenModal" runat="server"></div>
            &nbsp;
            <hr class="hrModal"/>
            <br />
            <asp:Button ID="btnAceptarModal" runat="server" Text="Aceptar" CssClass="miBoton btnRegistrar" />
            <asp:Button ID="btnCerrarModal" runat="server" Text="Cerrar" CssClass="miBoton btnEliminar" />
        </div>
    </div> 
    <div id="myModalAsociar" class="modal" style="display: none;" runat="server">
    <div class="modal-content">
        <h2 style="text-align: center;">Asociar Radicación</h2>
        <hr class="hrModal"/>
        <br />
        <asp:Label runat="server" Text="Nuevo No. Radicación: " CssClass="SeguFijoLabel" />
        <asp:TextBox ID="txtNuevoNoRadicacion" runat="server" CssClass="textBoxDatosIngreso" Width="200px" />
        <br /><br />
        <div id="textoResultadoAsociar" runat="server"></div>
        <hr class="hrModal"/>
        <br />
        <asp:Button ID="btnBuscarAsociar" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" OnClick="btnBuscarAsociar_Click" />
        <asp:Button ID="btnConfirmarAsociar" runat="server" Text="Confirmar" CssClass="miBoton btnRegistrar" Visible="False" OnClick="btnConfirmarAsociar_Click" />
        <asp:Button ID="btnCerrarModalAsociar" runat="server" Text="Cerrar" CssClass="miBoton btnEliminar" OnClick="btnCerrarModalAsociar_Click" />
        <asp:HiddenField ID="hdfIdAsociar" runat="server" />
        <asp:HiddenField ID="hdfNitAsociar" runat="server" />
        <asp:HiddenField ID="hdfNumIdentAsociar" runat="server" />
        <asp:HiddenField ID="hdfFecIniAsociar" runat="server" />
        <asp:HiddenField ID="hdfFecFinAsociar" runat="server" />
        <asp:HiddenField ID="hdfEstadoCargaAsociar" runat="server" />
    </div>
</div>
</asp:Content>
