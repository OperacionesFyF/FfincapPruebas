<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ContabilidadSinAplicar.aspx.vb" Inherits="Ffincap.ContabilidadSinAplicar" %>
<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
    <link rel="stylesheet" href="https://cdnjs.cloudflare.com/ajax/libs/font-awesome/6.5.0/css/all.min.css" />

    <style type="text/css">
.grdConfi td {
    position: relative;
}

.grdConfi input[type="submit"] {
    padding: 12px;
    margin: 4px;
    border: none;
    border-radius: 10px;
    font-weight: 700;
    font-size: 0;
    cursor: pointer;
    transition: all 0.4s cubic-bezier(0.175, 0.885, 0.32, 1.275);
    position: relative;
    overflow: hidden;
    width: 44px;
    height: 44px;
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
}

.grdConfi input[type="submit"]::after {
    font-size: 18px;
    position: absolute;
    top: 50%;
    left: 50%;
    transform: translate(-50%, -50%);
    transition: all 0.3s ease;
}

.grdConfi input[type="submit"]::before {
    content: '';
    position: absolute;
    top: 0;
    left: -100%;
    width: 100%;
    height: 100%;
    background: linear-gradient(90deg, transparent, rgba(255,255,255,0.4), transparent);
    transition: left 0.5s;
    z-index: 1;
}

.grdConfi input[type="submit"]:hover::before {
    left: 100%;
}


.grdConfi input[value="Editar"]::after,
.grdConfi input[value="Edit"]::after {
    content: '✏️';
}

.grdConfi input[value="Editar"],
.grdConfi input[value="Edit"] {
    background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
    color: white;
    box-shadow: 0 4px 15px rgba(102, 126, 234, 0.4), 
                0 1px 3px rgba(0, 0, 0, 0.12);
}

.grdConfi input[value="Editar"]:hover,
.grdConfi input[value="Edit"]:hover {
    background: linear-gradient(135deg, #5568d3 0%, #653a8b 100%);
    box-shadow: 0 8px 25px rgba(102, 126, 234, 0.6),
                0 4px 10px rgba(0, 0, 0, 0.15);
    transform: translateY(-3px) scale(1.08);
}

.grdConfi input[value="Editar"]:hover::after,
.grdConfi input[value="Edit"]:hover::after {
    transform: translate(-50%, -50%) rotate(-15deg) scale(1.2);
}

.grdConfi input[value="Actualizar"]::after,
.grdConfi input[value="Update"]::after {
    content: '✓';
    font-size: 24px;
    font-weight: bold;
}

.grdConfi input[value="Actualizar"],
.grdConfi input[value="Update"] {
    background: linear-gradient(135deg, #11998e 0%, #38ef7d 100%);
    color: white;
    box-shadow: 0 4px 15px rgba(17, 153, 142, 0.4),
                0 1px 3px rgba(0, 0, 0, 0.12);
    animation: pulseGreen 2s infinite;
}

.grdConfi input[value="Actualizar"]:hover,
.grdConfi input[value="Update"]:hover {
    background: linear-gradient(135deg, #0e8077 0%, #2dd368 100%);
    box-shadow: 0 8px 25px rgba(17, 153, 142, 0.6),
                0 4px 10px rgba(0, 0, 0, 0.15);
    transform: translateY(-3px) scale(1.08);
    animation: none;
}

.grdConfi input[value="Actualizar"]:hover::after,
.grdConfi input[value="Update"]:hover::after {
    transform: translate(-50%, -50%) scale(1.3);
}


.grdConfi input[value="Cancelar"]::after,
.grdConfi input[value="Cancel"]::after {
    content: '✕';
    font-size: 22px;
    font-weight: bold;
}

.grdConfi input[value="Cancelar"],
.grdConfi input[value="Cancel"] {
    background: linear-gradient(135deg, #f093fb 0%, #f5576c 100%);
    color: white;
    box-shadow: 0 4px 15px rgba(245, 87, 108, 0.4),
                0 1px 3px rgba(0, 0, 0, 0.12);
}

.grdConfi input[value="Cancelar"]:hover,
.grdConfi input[value="Cancel"]:hover {
    background: linear-gradient(135deg, #e07fe8 0%, #e04357 100%);
    box-shadow: 0 8px 25px rgba(245, 87, 108, 0.6),
                0 4px 10px rgba(0, 0, 0, 0.15);
    transform: translateY(-3px) scale(1.08);
}

.grdConfi input[value="Cancelar"]:hover::after,
.grdConfi input[value="Cancel"]:hover::after {
    transform: translate(-50%, -50%) rotate(90deg) scale(1.2);
}


.grdConfi input[type="submit"]:active {
    transform: translateY(-1px) scale(0.95);
    box-shadow: 0 2px 8px rgba(0,0,0,0.2);
}


.grdConfi input[value="Editar"]:hover,
.grdConfi input[value="Edit"]:hover,
.grdConfi input[value="Actualizar"]:hover,
.grdConfi input[value="Update"]:hover,
.grdConfi input[value="Cancelar"]:hover,
.grdConfi input[value="Cancel"]:hover {
    font-size: 10px;
    width: auto;
    padding: 12px 16px;
    letter-spacing: 1px;
}



.grdConfi input[type="text"],
.grdConfi textarea {
    width: 100%;
    padding: 12px 16px;
    border: 2px solid #e0e0e0;
    border-radius: 8px;
    font-size: 14px;
    transition: all 0.3s ease;
    background-color: #fff;
    box-shadow: 0 2px 4px rgba(0,0,0,0.05);
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
}

.grdConfi input[type="text"]:focus,
.grdConfi textarea:focus {
    outline: none;
    border-color: #667eea;
    background-color: #f8f9ff;
    box-shadow: 0 0 0 4px rgba(102, 126, 234, 0.1),
                0 4px 12px rgba(102, 126, 234, 0.15);
    transform: translateY(-2px);
}



.grdConfi tr[style*="background-color:#FFFF99"],
.grdConfi tr[style*="background-color: rgb(255, 255, 153)"] {
    background: linear-gradient(135deg, #fff9e6 0%, #fffaed 100%) !important;
    box-shadow: 0 4px 20px rgba(0,0,0,0.1) !important;
    position: relative;
    animation: slideIn 0.5s ease-out;
}

.grdConfi tr[style*="background-color:#FFFF99"] td,
.grdConfi tr[style*="background-color: rgb(255, 255, 153)"] td {
    border-top: 2px solid #ffd700 !important;
    border-bottom: 2px solid #ffd700 !important;
    padding: 16px !important;
}


.grdConfi tr[style*="background-color:#FFFF99"]::before,
.grdConfi tr[style*="background-color: rgb(255, 255, 153)"]::before {
    content: '✏️ EDITANDO';
    position: absolute;
    left: -80px;
    top: 50%;
    transform: translateY(-50%);
    background: linear-gradient(135deg, #ffd700 0%, #ffed4e 100%);
    color: #333;
    padding: 6px 12px;
    border-radius: 20px;
    font-size: 10px;
    font-weight: bold;
    letter-spacing: 1px;
    box-shadow: 0 2px 8px rgba(0,0,0,0.2);
    animation: bounce 2s infinite;
}


@keyframes pulseGreen {
    0%, 100% {
        box-shadow: 0 4px 15px rgba(17, 153, 142, 0.4),
                    0 1px 3px rgba(0, 0, 0, 0.12);
    }
    50% {
        box-shadow: 0 4px 20px rgba(17, 153, 142, 0.6),
                    0 1px 3px rgba(0, 0, 0, 0.12);
    }
}

@keyframes slideIn {
    from {
        opacity: 0;
        transform: translateX(-20px);
    }
    to {
        opacity: 1;
        transform: translateX(0);
    }
}

@keyframes bounce {
    0%, 100% {
        transform: translateY(-50%) translateX(0);
    }
    50% {
        transform: translateY(-50%) translateX(-5px);
    }
}

.grdConfi tr:hover:not([style*="background-color"]) {
    background-color: #f8f9ff !important;
    transition: background-color 0.3s ease;
}


.grdConfi td {
    transition: all 0.3s ease;
}


.grdConfi td:last-child {
    white-space: nowrap;
    padding: 12px 8px !important;
}


@keyframes spin {
    to { transform: rotate(360deg); }
}

.grdConfi input[type="submit"]:disabled {
    opacity: 0.6;
    cursor: not-allowed;
    position: relative;
}

.grdConfi input[type="submit"]:disabled::after {
    content: '⏳';
    animation: spin 1s linear infinite;
}
    </style>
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
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="8" Width="55%" AllowPaging="True" AllowSorting="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging" OnRowEditing="grdConfi_RowEditing" OnRowUpdating="grdConfi_RowUpdating" OnRowCancelingEdit="grdConfi_RowCancelingEdit">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                         <asp:BoundField DataField="SECUENCIAL_INCAPACIDAD" HeaderText="SECUENCIAL_INCAPACIDAD" SortExpression="SECUENCIAL_INCAPACIDAD" Visible="False" />
                         <asp:BoundField DataField="SECUENCIAL_INCAPACIDAD" HeaderText="SECUENCIAL">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NIT" HeaderText="Nit" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="NUMERO_IDENTIFICACION" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="APELLIDOS NOMBRES" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="CONCEPTO" HeaderText="CONCEPTO" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NOMBRE_CONCEPTO" HeaderText="NOMBRE_CONCEPTO" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="CANTIDAD" HeaderText="DIAS" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="OBSERVACIONES" HeaderText="OBSERVACIONES">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALOR" HeaderText="VALOR" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_ACUMULA" HeaderText="FECHA_ACUMULA" DataFormatString="{0:dd/MM/yyyy}" ReadOnly="True">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                       <asp:TemplateField HeaderText="NUMERO_INCAPACIDAD">
    <ItemTemplate>
        <asp:Label ID="lblNumeroIncapacidad" runat="server" 
                   Text='<%# Eval("NUMERO_INCAPACIDAD") %>' />
    </ItemTemplate>
    <EditItemTemplate>
        <asp:TextBox ID="txtNumeroIncapacidad" runat="server" 
                     Text='<%# Bind("NUMERO_INCAPACIDAD") %>'
                     CssClass="textBoxDatosIngreso" />
    </EditItemTemplate>
    <HeaderStyle HorizontalAlign="Center" />
    <ItemStyle HorizontalAlign="Center" />
</asp:TemplateField>
                       <asp:TemplateField HeaderText="Acciones">
    <ItemTemplate>
        <asp:LinkButton ID="btnEditar" runat="server" CommandName="Edit" CssClass="btnIcono" ToolTip="Editar">
            <i class="fa-solid fa-pen-to-square"></i>
        </asp:LinkButton>

        <asp:LinkButton ID="btnAsociar" runat="server" CommandName="Asociar"
            CommandArgument='<%# Eval("SECUENCIAL_INCAPACIDAD") %>' CssClass="btnIcono" ToolTip="Asociar">
            <i class="fa-solid fa-link"></i>
        </asp:LinkButton>
    </ItemTemplate>

    <EditItemTemplate>
        <asp:LinkButton ID="btnActualizar" runat="server" CommandName="Update" CssClass="btnIcono" ToolTip="Actualizar">
            <i class="fa-solid fa-check"></i>
        </asp:LinkButton>

        <asp:LinkButton ID="btnCancelar" runat="server" CommandName="Cancel" CssClass="btnIcono" ToolTip="Cancelar">
            <i class="fa-solid fa-xmark"></i>
        </asp:LinkButton>
    </EditItemTemplate>

    <HeaderStyle HorizontalAlign="Center" />
    <ItemStyle HorizontalAlign="Center" />
</asp:TemplateField>
    
                    </Columns>
                    <FooterStyle CssClass="footer" />
                    <HeaderStyle HorizontalAlign="Center" />
                    <PagerStyle CssClass="pgr"/>
                    <RowStyle HorizontalAlign="Left" />
                    <EditRowStyle BackColor="#c7e7ff" />
                </asp:GridView>
            </td>
        </tr>
<tr>
    <td align="center" style="padding: 20px;">
        <asp:Button ID="btnExportarExcel" runat="server" Text="📊 Exportar a Excel" 
            CssClass="myButton" 
            Style="background: linear-gradient(135deg, #28a745 0%, #20c997 100%); 
                   color: white; 
                   padding: 12px 30px; 
                   font-size: 16px; 
                   font-weight: bold; 
                   border: none; 
                   border-radius: 8px; 
                   cursor: pointer; 
                   box-shadow: 0 4px 15px rgba(40, 167, 69, 0.4);
                   transition: all 0.3s ease;" />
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