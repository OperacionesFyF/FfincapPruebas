<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoRecibosCaja.aspx.vb" Inherits="Ffincap.ListadoRecibosCaja" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <style>
        /* Estilos para el badge de estado dentro del grid */
        .badge-estado {
            display: inline-block;
            padding: 3px 10px;
            border-radius: 12px;
            font-size: 12px;
            font-weight: 600;
            letter-spacing: 0.3px;
        }
    </style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%">
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td align="center">
                <asp:Label ID="lblRecibo" runat="server" Text="Recibo Caja: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusqueda" runat="server" CssClass="textBoxDatosIngreso" Width="10%" />

                <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                <%-- DataTextField="EMPRESA" muestra nombre; DataValueField="NIT" permite buscar por NIT --%>
                <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso"
                    Width="160px" AutoPostBack="True" />

                <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd"
                    CssClass="textBoxDatosIngreso" Width="10%" />

                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>
        </tr>
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False"
                    CellPadding="4" CssClass="Grilla" DataKeyNames="RECIBO_CAJA"
                    ForeColor="#333333" GridLines="None" ShowFooter="True"
                    PageSize="15" Width="80%" AllowPaging="True"
                    OnPageIndexChanging="grdConfi_PageIndexChanging"
                    OnRowDataBound="grdConfi_RowDataBound">

                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <%-- Clave oculta --%>
                        <asp:BoundField DataField="RECIBO_CAJA" HeaderText="RECIBO_CAJA"
                            SortExpression="RECIBO_CAJA" Visible="False" />

                        <asp:BoundField DataField="RECIBO_CAJA" HeaderText="Recibo Caja">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>

                        <asp:BoundField DataField="NIT" HeaderText="NIT">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>

                        <asp:BoundField DataField="FECHA_PAGO" HeaderText="Fecha Pago"
                            DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>

                        <asp:BoundField DataField="NOMBRE_ENTIDAD" HeaderText="Entidad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>

                        <asp:BoundField DataField="VALOR_PAGADO" HeaderText="Valor Pagado"
                            DataFormatString="{0:N0}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Right" />
                        </asp:BoundField>

       
                        <asp:TemplateField HeaderText="Estado Pago">
                            <ItemTemplate>
                                <asp:Label ID="lblEstadoPago" runat="server"
                                    CssClass="badge-estado" Text="" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>

                        <asp:TemplateField HeaderText="Seleccionar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server"
                                    AlternateText="Seleccionar" ImageAlign="Middle"
                                    CssClass="imagenGrilla" ImageUrl="~/Imagenes/seleccionar.png"
                                    ToolTip="Seleccionar" Height="15px"
                                    OnClick="imgbttDetalleSeleccion_Click" />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                    </Columns>

                    <FooterStyle CssClass="footer" />
                    <HeaderStyle HorizontalAlign="Center" />
                    <PagerStyle CssClass="pgr" />
                    <RowStyle HorizontalAlign="Left" />
                </asp:GridView>
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg"
                    Height="25px" Visible="false" />
                <asp:Label ID="lblError" runat="server" CssClass="errorPersonalizado"
                    Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg"
                    Height="20px" Visible="false" />
                <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaPersonalizado"
                    Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png"
                    Height="20px" Visible="false" />
                <asp:Label ID="lblExito" runat="server" CssClass="exitoPersonalizado"
                    Width="90%" Visible="false" />
            </td>
        </tr>
        <tr><td>&nbsp;</td></tr>
    </table>
</asp:Content>
