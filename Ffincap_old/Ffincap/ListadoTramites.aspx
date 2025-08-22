<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoTramites.aspx.vb" Inherits="Ffincap.ListadoTramites" %>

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
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr width="50%">
            <td align="center">
                <asp:Label ID="lblBusNumRad" runat="server" Text="Núm radicado: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha inicio: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Label ID="lblBusFecFF" runat="server" Text="Fecha F&F: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecFF" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>            
        </tr>
        <tr>
            <td align="center"> 
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla" DataKeyNames="NUMRAD" 
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="17" Width="50%" AllowPaging="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="NUMRAD" HeaderText="NUMRAD" SortExpression="NUMRAD" Visible="False" />
                        <asp:BoundField DataField="NUMRAD" HeaderText="NumRad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NO_RADICACION" HeaderText="Número radicación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NIT" HeaderText="Nit">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Identificación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="DIAGNOSTICO" HeaderText="Diagnóstico">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="Fecha inicio" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="Fecha fin" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="Días">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_RECEPCION" HeaderText="Fecha FF" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALINC" HeaderText="Valor incapacidad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMRAD" HeaderText="NUMRAD" Visible="false">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        
                        <asp:TemplateField HeaderText="Devuelta">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttDevuelta" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/devuelta.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttDevuelta_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                        <asp:TemplateField HeaderText="Rechazada">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttRechazada" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/rechazada.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttRechazada_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                        <asp:TemplateField HeaderText="Autoriza pago">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttAutorizaPago" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/autorizaPago.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttAutorizaPago_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                        <asp:TemplateField HeaderText="Autoriza sin pago">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttAutorizaSinPago" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/autorizaSinPago.png" ToolTip="Seleccionar" Height="15px"  OnClick="imgbttAutorizaSinPago_Click" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                                                <asp:TemplateField HeaderText="pdf">
    <ItemTemplate>
       <asp:ImageButton ID="UnirYDescargarPdfs" runat="server" 
    AlternateText="Seleccionar" 
    ImageAlign="Middle" 
    CssClass="imagenGrilla" 
    ImageUrl="~/Imagenes/pdf.png" 
    ToolTip="Seleccionar" 
    Height="15px" 
    OnClick="UnirYDescargarPdfs_Click"  
     Visible="false" />
    </ItemTemplate>
    <HeaderStyle HorizontalAlign="Center"/>
    <ItemStyle HorizontalAlign="Center" />
</asp:TemplateField>  
                    </Columns>
                    <FooterStyle CssClass="footer" />
                    <HeaderStyle HorizontalAlign="Center" />
                    <PagerStyle CssClass="pgr"/>
                    <RowStyle HorizontalAlign="Left" />
                </asp:GridView>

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
                <asp:HiddenField ID="hdfNumRad" runat="server" Value="0" />
                <asp:HiddenField ID="hdfNumRadicado" runat="server" Value="0" />
                <asp:HiddenField ID="hdfNumIdentificacion" runat="server" Value="0" />
                <asp:HiddenField ID="hdfFecInicio" runat="server" Value="0" />
                <asp:HiddenField ID="hdfFecFinal" runat="server" Value="0" />
            </td>
        </tr>
    </table>

    <div id="myModal" class="modal" style="display: none;" runat="server">
        <div class="modal-content">
            <h2 id="tituloModal" style="text-align: center;" runat="server"></h2>
            &nbsp;
            <hr class="hrModal"/>
            <br />
            <p id="textoContenModal" runat="server"></p>
            &nbsp;
            <hr class="hrModal"/>
            <br />
            <asp:Button ID="btnAceptarModal" runat="server" Text="Aceptar" CssClass="miBoton btnRegistrar" />
            <asp:Button ID="btnCerrarModal" runat="server" Text="Cerrar" CssClass="miBoton btnEliminar" />
        </div>
    </div> 

</asp:Content>
