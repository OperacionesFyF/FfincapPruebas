<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoRecursosHumanos.aspx.vb" Inherits="Ffincap.ListadoRecursosHumanos" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
     <asp:Panel ID="pnlContenido" runat="server">

    <table class="datagridListado" width="100%" >
        <tr width="50%">
            <td align="center">
                <asp:Label ID="lblBusNumRad" runat="server" Text="Secuencial: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusNumIdent" runat="server" Text="Num identificacion: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusFecIni" runat="server" Text="inicio: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Label ID="lblBusFecFF" runat="server" Text="Fecha F&F: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecFF" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Label ID="lblBusEstado" runat="server" Text="Estado: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusEstado" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>            
        </tr>
    </table>
    <table class="datagridListado" width="100%" >
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td align="center"> 
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="19" CssClass="Grilla" DataKeyNames="SECUENCIAL_INCAPACIDAD" 
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="8" Width="80%" AllowPaging="True" AllowSorting="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="Secuencial Incapacidad" HeaderText="SECUENCIAL_INCAPACIDAD" SortExpression="SECUENCIAL_INCAPACIDAD" Visible="False" />
                        <asp:BoundField DataField="SECUENCIAL_INCAPACIDAD" HeaderText="Secuencial">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NIT" HeaderText="Nit">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Identificacion">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="Apellidos Nombres">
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
                        <asp:BoundField DataField="NUMERO_DIAS" HeaderText="Dias">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="OBSERVACIONES" HeaderText="Observaciones">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_RADICACION" HeaderText="Fecha carga" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                          <asp:BoundField DataField="ERROR_CARGA" HeaderText="ESTADO" >
                          <HeaderStyle HorizontalAlign="Center" />
                          <ItemStyle HorizontalAlign="Center" />
                      </asp:BoundField>
                      <asp:TemplateField HeaderText="Cargar">
                        <ItemTemplate>
                            <asp:ImageButton ID="imgbttCargar" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCargar_Click"   Visible="false"/>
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
            <td colspan="2" style="text-align: center;">
               <asp:Button ID="btnCargar" runat="server" Text="Cargar" CssClass="miBoton btnRegistrar" OnClick="btnCargar_Click" />
                <asp:Button ID="btnActualizar" runat="server" Text="Actualizar" CssClass="miBoton btnActualizar" Style="background: #1AAD00;" OnClick="btnActualizar_Click" />
            </td>
        </tr>
            <tr>
          
              <td colspan="6" style="text-align: center; padding: 40px 0;">
                <asp:Button ID="btnDescargarExcel" runat="server" 
                            Text="Descargar Excel Recursos Humanos" 
                            CssClass="miBoton btnRegistrar btn-modern" 
                            OnClick="btnDescargarExcel_Click" 
                            style="width: 20%; height: auto;" />
              </td>
            </tr>
        <tr>
            <td>&nbsp;</td>
        </tr>
         </table>
            </asp:Panel>

          <table class="datagridListado" width="100%" >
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