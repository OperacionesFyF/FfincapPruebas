<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoPagosTotales.aspx.vb" Inherits="Ffincap.ListadoPagosTotales" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%" >
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr width="50%">
               <td align="center">
        <table style="width:80%;" class="filtrosBusqueda">
            <tr>
                <td>
                    <asp:Label ID="lblBusNumRad" runat="server" Text="Núm radicado:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="90px" />
                </td>
                <td>
                    <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="100px" />
                </td>
                <td>
                    <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha inicio:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusFecIni" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="90px" />
                </td>
                <td>
                    <asp:Label ID="lblBusFecFF" runat="server" Text="Fecha F&F:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusFecFF" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="90px" />
                </td>          
                <td>
                    <asp:Label ID="lblEstado" runat="server" Text="Estado:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEstados" runat="server" CssClass="textBoxDatosIngreso" Width="90px"></asp:DropDownList>
                </td>
                <td>
                    <asp:Label ID="lblEPS" runat="server" Text="EPS:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEPS" runat="server" CssClass="textBoxDatosIngreso" Width="90px"></asp:DropDownList>
                </td>
                <td>
                    <asp:Label ID="lblOrigen" runat="server" Text="Origen:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlOrigen" runat="server" CssClass="textBoxDatosIngreso" Width="90px"></asp:DropDownList>
                </td>
                   <td>
                       <asp:Label ID="lblFecPago" runat="server" Text="Fecha Pago:" CssClass="SeguFijoLabel" />
                       <asp:TextBox ID="txtFecPago" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="90px" />
                   </td> 
                  <td>
                          <asp:Label ID="lblCausal" runat="server" Text="Causal:" CssClass="SeguFijoLabel" />
                          <asp:DropDownList ID="ddlCausal" runat="server" CssClass="textBoxDatosIngreso" Width="90px"></asp:DropDownList>
                      </td>
                    <td colspan="4" align="center">
                    <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
                </td>

                 <td colspan="4" align="center">
                    <asp:Button ID="btnLimpiar" runat="server" Text="Borrar filtros" CssClass="myButton" />
                </td>
            </tr>
        </table>
    </td>       
        </tr>
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla" DataKeyNames="NUMRAD" 
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="17" Width="85%" AllowPaging="True" AllowSorting="true"
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="NUMRAD" HeaderText="NUMRAD" SortExpression="NUMRAD" Visible="False" />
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
                             <asp:BoundField DataField="DESCRIPCION_ORIGEN_ENFERMEDAD" HeaderText="Origen">
                          <HeaderStyle HorizontalAlign="Center" />
                          <ItemStyle HorizontalAlign="Center" />
                      </asp:BoundField>
                            <asp:BoundField DataField="NOMBRE_ENTIDAD" HeaderText="Entidad">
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
                        <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="Días" ItemStyle-ForeColor="Green">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMDIAREC" HeaderText="Días Rec" ItemStyle-ForeColor="Red">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECRECEMP" HeaderText="Fecha empresa" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECINCEPS" HeaderText="Fecha Radicacion" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado incapacidad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALINC" HeaderText="Valor incapacidad" DataFormatString="{0:n0}" ItemStyle-ForeColor="Green">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="TOTALPAGO" HeaderText="Valor Pagado EPS" DataFormatString="{0:n0}" ItemStyle-ForeColor="Red">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="TOTAL_ARL" HeaderText="Valor Pagado ARL" DataFormatString="{0:n0}" ItemStyle-ForeColor="Red">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>        
                           <asp:BoundField DataField="CAUDEV" HeaderText="Causal Pago">
                          <HeaderStyle HorizontalAlign="Center" />
                          <ItemStyle HorizontalAlign="Center" />
                      </asp:BoundField>               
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
                      <asp:TemplateField HeaderText="Seleccionar">
                      <ItemTemplate>
                          <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                              ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttDetalleSeleccion_Click"  />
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
    </table>
</asp:Content>
