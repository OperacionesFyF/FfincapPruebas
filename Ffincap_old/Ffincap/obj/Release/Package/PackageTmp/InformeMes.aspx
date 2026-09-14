<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="InformeMes.aspx.vb" Inherits="Ffincap.InformeMes" %>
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
    <asp:DropDownList ID="ddlAnios" runat="server" CssClass="textBoxDatosIngreso">
        <asp:ListItem Text="-- Seleccione --" Value="" />
        <asp:ListItem Text="2013" Value="2013" />
        <asp:ListItem Text="2014" Value="2014" />
        <asp:ListItem Text="2015" Value="2015" />
        <asp:ListItem Text="2016" Value="2016" />
        <asp:ListItem Text="2017" Value="2017" />
        <asp:ListItem Text="2018" Value="2018" />
        <asp:ListItem Text="2019" Value="2019" />
        <asp:ListItem Text="2020" Value="2020" />
        <asp:ListItem Text="2021" Value="2021" />
        <asp:ListItem Text="2022" Value="2022" />
        <asp:ListItem Text="2023" Value="2023" />
        <asp:ListItem Text="2024" Value="2024" />
        <asp:ListItem Text="2025" Value="2025" />
        <asp:ListItem Text="2026" Value="2026" />
        <asp:ListItem Text="HISTÓRICO" Value="todos" />
    </asp:DropDownList>
  
              <asp:Label ID="lblEstado" runat="server" Text="Estado:" CssClass="labelFijo" />
    <asp:DropDownList ID="ddlEstados" runat="server" CssClass="textBoxDatosIngreso">
        <asp:ListItem Text="-- Seleccione --" Value="" />
        <asp:ListItem Text="Autorizado pago parcial" Value="10" />
        <asp:ListItem Text="Autorizado para pago" Value="5" />
        <asp:ListItem Text="Autorizado sin pago" Value="9" />
        <asp:ListItem Text="Devuelta" Value="3" />
        <asp:ListItem Text="Eliminada" Value="6" />
        <asp:ListItem Text="Pagado" Value="7" />
        <asp:ListItem Text="Pago parcial" Value="11" />
        <asp:ListItem Text="Radicada" Value="1" />
        <asp:ListItem Text="Rechazada" Value="4" />
        <asp:ListItem Text="Reenviado" Value="8" />
        <asp:ListItem Text="Tramitada" Value="2" />
    </asp:DropDownList>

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

