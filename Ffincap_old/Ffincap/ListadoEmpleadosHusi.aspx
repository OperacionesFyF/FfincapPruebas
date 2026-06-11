<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoEmpleadosHusi.aspx.vb" Inherits="Ffincap.ListadoEmpleadosHusi" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <style type="text/css">
        .nowrap-text {
            white-space: nowrap;
            overflow: hidden;
            text-overflow: ellipsis;
            max-width: 200px; 
        }
        .contenedorBotones {
            display: flex;
            flex-direction: row;   
            gap: 6px;               
            align-items: center;    
        }
        .myButton {
            min-width: 70px;
        }      
        .filtrosBusqueda {
            border: none !important;
        }
        .filtrosBusqueda table {
            border: none !important;
            border-collapse: collapse !important;
        }
        .filtrosBusqueda td {
            border: none !important;
        }
        .datagridListado {
            border: none !important;
        }
        .datagridListado table {
            border: none !important;
        }
        .Grilla td {
            border: none !important;
        }
        .datagridListado table td, 
        .datagridListado table th {
            border-left: none !important;
            border-right: none !important;
        }
        .datagridListado table tbody td {
            border-bottom: 1px solid #E1EEF4;
            border-left: none !important;
            border-right: none !important;
            border-top: none !important;
        }
    </style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%">
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr class="filtrosBusqueda">
            <td align="center">
                <table style="width:80%;" class="filtrosBusqueda">
                    <tr>
               
                        <td>
                            <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="120px" />
                        </td>
                        <td>
                            <asp:Label ID="lblApellidosN" runat="server" Text="Apellidos Nombres:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtApellidosN" runat="server"  CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>
                        <td>
                            <asp:Label ID="lblEmail" runat="server" Text="Email:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtEmail" runat="server"  CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>          
                        <td>
                            <asp:Label ID="lblEmailJefe" runat="server" Text="EPS:" CssClass="SeguFijoLabel" />
                             <asp:TextBox ID="txtEmailJefe" runat="server"  CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>
                        <td>
                            <asp:Label ID="lblIdentificacionJefe" runat="server" Text="ESTADO:" CssClass="SeguFijoLabel" />
                              <asp:TextBox ID="txtIdentificacionJefe" runat="server"  CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>
                       
                        <td style="vertical-align:bottom;">
                            <div class="contenedorBotones">
                                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
                                <asp:Button ID="btnLimpiar" runat="server" Text="Borrar filtros" CssClass="myButton" />
                            </div>
                        </td>
                    </tr>
                </table>
            </td>
        </tr>
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla" DataKeyNames="NUMERO_IDENTIFICACION" 
                    ForeColor="#333333" GridLines="None" ShowFooter="True" PageSize="17" Width="80%" AllowPaging="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="NUMERO_IDENTIFICACION" SortExpression="NUMERO_IDENTIFICACION" Visible="False" />
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Número identificación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="Nombres">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" CssClass="nowrap-text" />
                        </asp:BoundField>
                        <asp:BoundField DataField="EMAIL" HeaderText="EMAIL">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="EMAIL_JEFE" HeaderText="EMAIL_JEFE" >
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="IDENTIFICACION_JEFE" HeaderText="IDENTIFICACION_JEFE">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                         <asp:TemplateField HeaderText="Selec">
                             <ItemTemplate>
                                 <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                     ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick="imgbttDetalleSeleccion_Click" />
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