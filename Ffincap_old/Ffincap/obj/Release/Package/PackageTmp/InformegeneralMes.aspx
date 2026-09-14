<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="InformegeneralMes.aspx.vb" Inherits="Ffincap.InformegeneralMes" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
    
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div style="display: flex; justify-content: center; align-items: center; padding-top: 40px;">
        <div class="cajaOpaca" style="max-width: 700px; width: 100%;">
            <div style="text-align: center; margin-bottom: 20px;">
                <h2 class="titulo-form">REPORTE MES</h2>
            </div>

            <asp:ScriptManager ID="ScriptManager1" runat="server" EnableScriptGlobalization="True" />

            <table id="tblExcepcion" runat="server" style="margin: 0 auto; width: 90%;">
   
                <tr>
                    <td colspan="2">
                        <asp:Label ID="lblMes" runat="server" Text="Mes:" CssClass="labelFijo" />
                        <asp:DropDownList ID="ddlMes" runat="server" CssClass="textBoxDatosIngreso">
                            <asp:ListItem Text="-- Seleccione --" Value="" />
                            <asp:ListItem Text="Enero" Value="1" />
                            <asp:ListItem Text="Febrero" Value="2" />
                            <asp:ListItem Text="Marzo" Value="3" />
                            <asp:ListItem Text="Abril" Value="4" />
                            <asp:ListItem Text="Mayo" Value="5" />
                            <asp:ListItem Text="Junio" Value="6" />
                            <asp:ListItem Text="Julio" Value="7" />
                            <asp:ListItem Text="Agosto" Value="8" />
                            <asp:ListItem Text="Septiembre" Value="9" />
                            <asp:ListItem Text="Octubre" Value="10" />
                            <asp:ListItem Text="Noviembre" Value="11" />
                            <asp:ListItem Text="Diciembre" Value="12" />
                        </asp:DropDownList>

                <asp:Label ID="lblAnio" runat="server" Text="Año:" CssClass="labelFijo" />
            <asp:TextBox ID="txtAnio" runat="server" CssClass="textBoxDatosIngreso" MaxLength="4" />

                    </td>
                </tr>

                <tr>
                    <td colspan="2" style="text-align: center; padding-top: 10px;">
                        <asp:Button ID="btnBuscar" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" />
                    </td>
                </tr>

                <tr><td colspan="2">&nbsp;</td></tr>

                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false" />
                    </td>
                </tr>

                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
                    </td>
                </tr>

                <tr>
                    <td colspan="2">
                        <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                        <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
                    </td>
                </tr>
            </table>
        </div>
    </div>
</asp:Content>

