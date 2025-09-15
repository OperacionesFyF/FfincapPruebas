

<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoLogs.aspx.vb" Inherits="Ffincap.ListadoLogs" %>
<asp:Content ID="Content3" ContentPlaceHolderID="head" runat="server">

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
    .datagridListado {
    margin: 0 auto; 
    display: table;
}

</style>
    
</asp:Content>
<asp:Content ID="Content2" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="80%" >
        <tr>
            <td align="center">
                <asp:Label ID="lblBusNumRad" runat="server" Text="Núm radicado: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />

                <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />

                <asp:Label ID="lblBusUsuario" runat="server" Text="Usuario: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusUsuario" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />            

                <asp:Label ID="lblBusFecha" runat="server" Text="Fecha: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecha" runat="server" CssClass="textBoxDatosIngreso" Width="7%" TextMode="Date" />

                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" OnClick="btnBusqueda_Click" />
            </td>            
        </tr>
        <tr>
            <td>
            <asp:GridView ID="gvLogs" runat="server" AutoGenerateColumns="False" 
    CellPadding="4" CssClass="Grilla" ForeColor="#333333" GridLines="None"
    ShowFooter="True" PageSize="10" Width="100%" AllowPaging="True"
    OnPageIndexChanging="gvLogs_PageIndexChanging">

    <AlternatingRowStyle CssClass="alt" />

    <Columns>
        <asp:BoundField DataField="id" HeaderText="ID" Visible="False" />

        <asp:BoundField DataField="log_message" HeaderText="Mensaje">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Left" />
        </asp:BoundField>

        <asp:BoundField DataField="Fecha" HeaderText="Fecha" DataFormatString="{0:yyyy-MM-dd HH:mm:ss}">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>

        <asp:BoundField DataField="Nivel" HeaderText="Nivel">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>

        <asp:BoundField DataField="USUARIO" HeaderText="Usuario">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>

        <asp:BoundField DataField="PROCESO" HeaderText="Proceso">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>

        <asp:BoundField DataField="IDENTIFICADOR" HeaderText="Identificador">
            <HeaderStyle HorizontalAlign="Center" />
            <ItemStyle HorizontalAlign="Center" />
        </asp:BoundField>
    </Columns>

    <PagerSettings Mode="NumericFirstLast" PageButtonCount="5" Position="Bottom" />
    <FooterStyle CssClass="footer" />
    <HeaderStyle HorizontalAlign="Center" />
    <PagerStyle CssClass="pgr"/>
    <RowStyle HorizontalAlign="Left" />
</asp:GridView>
                <asp:Label ID="lblMensaje" runat="server" CssClass="error-message" ForeColor="Red"></asp:Label>
            </td>
        </tr>
    </table>
</asp:Content>
