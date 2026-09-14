<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoIncapsFormWeb.aspx.vb" Inherits="Ffincap.ListadoIncapsFormWeb" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <table class="datagridListado" width="100%" >
        <tr>
            <td align="center">
                <asp:Label ID="lblBusFecNac" runat="server" Text="Fecha de radicación: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecNac" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>
        </tr>
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla" DataKeyNames="FECHA_RADICACION" 
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="10" Width="40%" AllowPaging="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="FECHA_RADICACION" HeaderText="FECHA_RADICACION" SortExpression="FECHA_RADICACION" Visible="False" />
                        <asp:BoundField DataField="FECHA_RADICACION" HeaderText="FECHA RADICACION" DataFormatString="{0:dd/MM/yyyy}" >
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="CANTIDAD" HeaderText="CANTIDAD" >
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