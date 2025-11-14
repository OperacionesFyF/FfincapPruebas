<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="DescuadreCaja.aspx.vb" Inherits="Ffincap.DescuadreCaja" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
    <style>
        .tabs-container {
            display: flex;
            width: 100%;
            margin-top: 20px;
        }
        
        .tabs-vertical {
            width: 200px;
            border-right: 2px solid #ddd;
            padding-right: 0;
        }
        
        .tab-item {
            padding: 15px 20px;
            cursor: pointer;
            background-color: #f5f5f5;
            border-bottom: 1px solid #ddd;
            transition: all 0.3s ease;
            font-weight: 500;
            color: #333;
        }
        
        .tab-item:hover {
            background-color: #e8e8e8;
        }
        
        .tab-item.active {
            background-color: #fff;
            border-left: 4px solid #007bff;
            color: #007bff;
            font-weight: 600;
        }
        
        .tab-content-area {
            flex: 1;
            padding-left: 20px;
        }
        
        .tab-panel {
            display: none;
        }
        
        .tab-panel.active {
            display: block;
        }
        
        .tab-header {
            background-color: #f8f9fa;
            padding: 15px;
            margin-bottom: 15px;
            border-left: 4px solid #007bff;
        }
        
        .tab-header h3 {
            margin: 0;
            color: #333;
            font-size: 18px;
        }
        
        .tab-info {
            display: flex;
            gap: 20px;
            margin-top: 10px;
            font-size: 14px;
            color: #666;
        }
        .resumen-totales {
    display: flex;
    justify-content: center;
    flex-wrap: wrap;
    gap: 30px;
    margin-top: 25px;
}

.tarjeta-total {
    background: #ffffff;
    border: 2px solid #e0e0e0;
    border-radius: 15px;
    padding: 20px 35px;
    text-align: center;
    box-shadow: 0 4px 10px rgba(0,0,0,0.05);
    transition: all 0.3s ease;
    min-width: 260px;
}

.tarjeta-total:hover {
    border-color: #007bff;
    box-shadow: 0 6px 15px rgba(0, 123, 255, 0.1);
    transform: translateY(-3px);
}

.tarjeta-total .titulo {
    display: block;
    font-size: 16px;
    color: #555;
    margin-bottom: 8px;
    font-weight: 600;
}

.tarjeta-total .valor {
    font-size: 22px;
    color: #007bff;
    font-weight: 700;
}
.tab-panel {
    max-height: 480px; 
    overflow-y: auto; 
    overflow-x: hidden;
    padding: 15px;
    border-radius: 10px;
    border: 1px solid #e0e0e0;
    background: #ffffff;
    box-shadow: inset 0 2px 6px rgba(0, 0, 0, 0.05);
    scrollbar-width: thin; 
    scrollbar-color: #007bff #f1f1f1;
}


.tab-panel::-webkit-scrollbar {
    width: 8px;
}

.tab-panel::-webkit-scrollbar-thumb {
    background-color: #007bff;
    border-radius: 10px;
}

.tab-panel::-webkit-scrollbar-thumb:hover {
    background-color: #0056b3;
}

.tab-panel::-webkit-scrollbar-track {
    background: #f1f1f1;
}


    </style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%">
        <tr width="50%">
            <td align="center">
                <asp:Label ID="lblBusNumRad" runat="server" Text="Secuencial: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusNumIdent" runat="server" Text="Num identificacion: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha pago: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />           
                <asp:Label ID="lblBusEstado" runat="server" Text="Recibo de caja : " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusEstado" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>
        </tr>
    </table>
<div class="resumen-totales">
    <div class="tarjeta-total">
        <span class="titulo">Total de Descuadre:</span>
        <asp:Label ID="lblValorInc" runat="server" CssClass="valor" />
    </div>
    <div class="tarjeta-total">
        <span class="titulo">Totales Incapacidad no entocontradas:</span>
        <asp:Label ID="lblValord" runat="server" CssClass="valor" />
    </div>
</div>

    <div class="tabs-container">
        <div class="tabs-vertical" id="tabsVertical">
            <asp:Repeater ID="rptTabs" runat="server">
                <ItemTemplate>
                    <div class="tab-item" data-tab="tab-<%# Container.ItemIndex %>" onclick="cambiarTab(this)">
                        RC: <%# Eval("RC_HUSI") %>
                        <br />
                        <small style="font-size: 11px; color: #666;"><%# Eval("TotalRegistros") %> registros</small>
                    </div>
                </ItemTemplate>
            </asp:Repeater>
        </div>

        <div class="tab-content-area">
            <asp:Repeater ID="rptTabContent" runat="server">
                <ItemTemplate>
                    <div class="tab-panel" id="tab-<%# Container.ItemIndex %>">
                        <div class="tab-header">
                            <h3>Recibo de Caja: <%# Eval("RC_HUSI") %></h3>
                            <div class="tab-info">
                                <span><strong>Total registros:</strong> <%# Eval("TotalRegistros") %></span>
                                <span><strong>Valor total:</strong> $<%# String.Format("{0:N0}", Eval("ValorTotal")) %></span>
                            </div>
                        </div>
                        
                        <asp:GridView ID="grdDetalle" runat="server" 
                            AutoGenerateColumns="False" 
                            CellPadding="19" 
                            CssClass="Grilla" 
                            DataSource='<%# Eval("Registros") %>'
                            ForeColor="#333333" 
                            GridLines="None" 
                            Width="90%">
                            <AlternatingRowStyle CssClass="alt" />
                            <Columns>
                                   <asp:BoundField DataField="NO_RADICACION" HeaderText="NO_RADICACION">
                                       <HeaderStyle HorizontalAlign="Center" />
                                       <ItemStyle HorizontalAlign="Center" />
                                   </asp:BoundField>
                                <asp:TemplateField HeaderText="SECUENCIAL">
                                    <ItemTemplate>
                                        <asp:TextBox ID="txtSecuencial" runat="server" 
                                            Text='<%# Eval("SECUENCIAL_KACTUS") %>'
                                            CssClass="textBoxDatosIngreso"
                                            Width="100px"
                                            style="text-align: center;" />
                                    </ItemTemplate>
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" />
                                </asp:TemplateField>
                                <asp:BoundField DataField="NO_IDENTIFICACION" HeaderText="IDENTIFICACION">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" />
                                </asp:BoundField>
                                <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="APELLIDOS NOMBRES">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Left" />
                                </asp:BoundField>
                                <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="FECHA INICIO" DataFormatString="{0:dd/MM/yyyy}">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" />
                                </asp:BoundField>
                                <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="FECHA FIN" DataFormatString="{0:dd/MM/yyyy}">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" />
                                </asp:BoundField>
                                <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="DIAS">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" />
                                </asp:BoundField>                       
                                <asp:BoundField DataField="VALOR_APROBADO" HeaderText="VALOR APROBADO" DataFormatString="{0:N0}">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Right" />
                                </asp:BoundField>                           
                                <asp:BoundField DataField="FECHA_PAGO_CONTABILIZACIÓN" HeaderText="FECHA PAGO" DataFormatString="{0:dd/MM/yyyy}">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" />
                                </asp:BoundField>
                                  <asp:BoundField DataField="OBSERVACIONES" HeaderText="OBSERVACIO">
                                  <HeaderStyle HorizontalAlign="Center" />
                                  <ItemStyle HorizontalAlign="Center" />
                              </asp:BoundField>
                                    <asp:BoundField DataField="ESTADO_CARGA" HeaderText="CAUSAL">
                                    <HeaderStyle HorizontalAlign="Center" />
                                    <ItemStyle HorizontalAlign="Center" />
                                </asp:BoundField>
                                <asp:TemplateField HeaderText="Seleccionar">
                                <ItemTemplate>
                                    <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server"
                                        AlternateText="Seleccionar"
                                        ImageAlign="Middle"
                                        CssClass="imagenGrilla"
                                        ImageUrl="~/Imagenes/seleccionar.png"
                                        ToolTip="Seleccionar"
                                        Height="15px"
                                        OnClick="imgbttDetalleSeleccion_Click" />
                                </ItemTemplate>
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:TemplateField>
                            </Columns>
                            <FooterStyle CssClass="footer" />
                            <HeaderStyle HorizontalAlign="Center" />
                            <RowStyle HorizontalAlign="Left" />
                        </asp:GridView>
                    </div>
                </ItemTemplate>
            </asp:Repeater>
        </div>
    </div>

    <table class="datagridListado" width="100%">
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
    </table>

    <script type="text/javascript">
        function cambiarTab(elemento) {
            var tabs = document.querySelectorAll('.tab-item');
            tabs.forEach(function (tab) {
                tab.classList.remove('active');
            });
            var panels = document.querySelectorAll('.tab-panel');
            panels.forEach(function (panel) {
                panel.classList.remove('active');
            });
            elemento.classList.add('active');
            var tabId = elemento.getAttribute('data-tab');
            document.getElementById(tabId).classList.add('active');
        }

        window.onload = function () {
            var primerTab = document.querySelector('.tab-item');
            if (primerTab) {
                cambiarTab(primerTab);
            }
        };
    </script>
</asp:Content>