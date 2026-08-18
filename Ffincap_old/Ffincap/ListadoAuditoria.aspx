

<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoAuditoria.aspx.vb" Inherits="Ffincap.ListadoAuditoria" %>
<asp:Content ID="Content3" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

<style type="text/css">
/* Asegurar que el grid esté debajo del menú */
.datagridListado {
    width: 98% !important;
    margin: 0 auto;
    position: relative;
    z-index: 1;
    clear: both;
    padding-top: 10px;
}

/* Contenedor con scroll horizontal */
.grid-container {
    overflow-x: auto;
    width: 100%;
    margin-top: 10px;
    position: relative;
    z-index: 1;
}

/* GridView compacto */
.datagridListado .Grilla {
    width: 100% !important;
    font-size: 10px !important;
    border-collapse: collapse;
    table-layout: auto;
    min-width: 1200px;
    position: relative;
    z-index: 1;
}

.datagridListado .Grilla th,
.datagridListado .Grilla td {
    padding: 3px 4px !important;
    white-space: nowrap;
    font-size: 9px !important;
    text-align: center !important;
    border-bottom: 1px solid #ddd;
}

.datagridListado .Grilla th {
    background-color: #f2f2f2;
    font-weight: bold;
    font-size: 8px !important;
    padding: 4px 3px !important;
    white-space: nowrap;
    position: sticky;
    top: 0;
    z-index: 2;
}

/* Alternar colores de filas */
.datagridListado .Grilla .alt {
    background-color: #f9f9f9;
}

.datagridListado .Grilla tr:hover {
    background-color: #e8f4f8;
}

/* Búsqueda más compacta */
.busqueda-container {
    display: flex;
    flex-wrap: wrap;
    justify-content: center;
    align-items: center;
    gap: 5px;
    padding: 10px;
    background: #f8f9fa;
    border-radius: 5px;
    margin-bottom: 10px;
    position: relative;
    z-index: 1;
}

.busqueda-container label {
    font-size: 11px;
    font-weight: bold;
    margin-right: 2px;
}

.busqueda-container input {
    font-size: 11px !important;
    padding: 3px 5px !important;
    height: auto !important;
    width: 120px !important;
}

.busqueda-container .myButton {
    font-size: 11px !important;
    padding: 4px 12px !important;
}

/* Asegurar que el contenido no se superponga */
#ContentPlaceHolder2 {
    clear: both;
    padding-top: 15px;
}

/* Ajuste para la tabla de contenido */
table.datagridListado {
    clear: both;
}
</style>
    
</asp:Content>
<asp:Content ID="Content2" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div style="clear: both; padding-top: 15px;">
        <div class="datagridListado">
            <!-- Barra de búsqueda más compacta -->
            <div class="busqueda-container">
                <asp:Label ID="lblBusUsuario" runat="server" Text="Usuario:" CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusUsuario" runat="server" CssClass="textBoxDatosIngreso" Width="120px" />

                <asp:Label ID="lblBusFecha" runat="server" Text="Fecha:" CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecha" runat="server" CssClass="textBoxDatosIngreso" Width="120px" TextMode="Date" />

                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" OnClick="btnBusqueda_Click" />
            </div>

            <!-- Grid con scroll horizontal -->
            <div class="grid-container">
                <asp:GridView ID="gvLogs" runat="server" 
                    AutoGenerateColumns="False" 
                    CellPadding="3" 
                    CssClass="Grilla" 
                    ForeColor="#333333" 
                    GridLines="None"
                    ShowFooter="True" 
                    PageSize="10" 
                    Width="100%" 
                    AllowPaging="True"
                    OnPageIndexChanging="gvLogs_PageIndexChanging">

                <AlternatingRowStyle CssClass="alt" />

                <Columns>
                    <asp:BoundField DataField="ID" HeaderText="ID" Visible="False" />
                    
                    <asp:BoundField DataField="USUARIO" HeaderText="Usuario">
                        <HeaderStyle HorizontalAlign="Center" Width="60px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="TOTAL_ACCIONES" HeaderText="Total Acc.">
                        <HeaderStyle HorizontalAlign="Center" Width="50px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="FECHA" HeaderText="Fecha/Hora" DataFormatString="{0:dd/MM/yyyy HH:mm}">
                        <HeaderStyle HorizontalAlign="Center" Width="80px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_PAGOS_CARGADOS_TOTAL" HeaderText="C.Pagos">
                        <HeaderStyle HorizontalAlign="Center" Width="45px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_PAGOS_PROCESADOS_OK" HeaderText="P.Val">
                        <HeaderStyle HorizontalAlign="Center" Width="45px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_AUT_SIN_PAGO_CARGADOS_TOTAL" HeaderText="C.Aut.SP">
                        <HeaderStyle HorizontalAlign="Center" Width="50px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_AUT_SIN_PAGO_PROCESADOS_OK" HeaderText="Aut.SP.Val">
                        <HeaderStyle HorizontalAlign="Center" Width="55px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_1" HeaderText="Rad">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_2" HeaderText="Tram">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_3" HeaderText="Dev">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_4" HeaderText="Rech">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_5" HeaderText="Aut.Pag">
                        <HeaderStyle HorizontalAlign="Center" Width="40px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_6" HeaderText="Elim">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_7" HeaderText="Pag">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_9" HeaderText="Aut.SP">
                        <HeaderStyle HorizontalAlign="Center" Width="35px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_10" HeaderText="Aut.PP">
                        <HeaderStyle HorizontalAlign="Center" Width="35px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_11" HeaderText="Pag.P">
                        <HeaderStyle HorizontalAlign="Center" Width="35px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_12" HeaderText="Tram.Rep">
                        <HeaderStyle HorizontalAlign="Center" Width="40px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ESTADO_14" HeaderText="Prev">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_CARGA_INCAP" HeaderText="C.Incap">
                        <HeaderStyle HorizontalAlign="Center" Width="40px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_REGISTROS_NUEVOS" HeaderText="Reg.N">
                        <HeaderStyle HorizontalAlign="Center" Width="35px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="CANT_ACTUALIZACIONES" HeaderText="Act">
                        <HeaderStyle HorizontalAlign="Center" Width="30px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>

                    <asp:BoundField DataField="ULTIMA_ACTUALIZACION" HeaderText="Fec.Act" DataFormatString="{0:dd/MM/yyyy HH:mm}">
                        <HeaderStyle HorizontalAlign="Center" Width="80px" />
                        <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>
                </Columns>

                <PagerSettings Mode="NumericFirstLast" PageButtonCount="5" Position="Bottom" />
                <FooterStyle CssClass="footer" />
                <HeaderStyle HorizontalAlign="Center" />
                <PagerStyle CssClass="pgr" />
                <RowStyle HorizontalAlign="Center" />
            </asp:GridView>
        </div>

        <asp:Label ID="lblMensaje" runat="server" CssClass="error-message" ForeColor="Red"></asp:Label>
    </div>
</asp:Content>