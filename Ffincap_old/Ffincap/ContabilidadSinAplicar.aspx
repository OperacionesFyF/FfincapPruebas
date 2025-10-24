<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ContabilidadSinAplicar.aspx.vb" Inherits="Ffincap.ContabilidadSinAplicar" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%" >
        <tr width="50%">
            <td align="center">
                <asp:Label ID="lblBusNumRad" runat="server" Text="Secuencial: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusNumIdent" runat="server" Text="Num identificacion: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha contabilidad: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Label ID="lblBusFecFF" runat="server" Text="Concepto: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecFF" runat="server" CssClass="textBoxDatosIngreso" Width="8%"/>            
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
                        <asp:BoundField DataField="SECUENCIAL_INCAPACIDAD" HeaderText="SECUENCIAL">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NIT" HeaderText="Nit">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="NUMERO_IDENTIFICACION">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="APELLIDOS NOMBRES">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="CONCEPTO" HeaderText="CONCEPTO" >
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NOMBRE_CONCEPTO" HeaderText="NOMBRE_CONCEPTO" >
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="CANTIDAD" HeaderText="DIAS">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="OBSERVACIONES" HeaderText="OBSERVACIONES">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALOR" HeaderText="VALOR ">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                          <asp:BoundField DataField="FECHA_ACUMULA" HeaderText="NO_RADICACION" DataFormatString="{0:dd/MM/yyyy}">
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