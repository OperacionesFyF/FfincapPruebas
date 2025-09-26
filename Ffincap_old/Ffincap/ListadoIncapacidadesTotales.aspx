<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoIncapacidadesTotales.aspx.vb" Inherits="Ffincap.ListadoIncapacidadesTotales" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
<<<<<<< HEAD
             <style type="text/css">
.nowrap-text {
    white-space: nowrap;
    overflow: hidden;
    text-overflow: ellipsis;
    max-width: 200px; 
}
     </style>
 
=======
     <style>
    
.filtrosBusqueda {
    margin: 10px auto;
    padding: 8px 2px;
    font-size: 12px;
    width: 90%;       
    table-layout: auto;
}



.SeguFijoLabel {
    display: block;
    font-size: 10px;
    font-weight: 500;
    color: #444;
    margin-bottom: 2px;
}


.textBoxDatosIngreso,
.form-control {
    width: 95%;
    padding: 5px 8px;
    font-size: 12px;
    border: 1px solid #ccc;
    border-radius: 4px;
    transition: 0.2s;
    box-sizing: border-box;
}


.textBoxDatosIngreso:focus,
.form-control:focus {
    border-color: #4a90e2;
    box-shadow: 0 0 3px rgba(74,144,226,0.3);
    outline: none;
}

.myButton {
    background: #4a90e2;
    color: #fff;
    font-size: 12px;
    padding: 6px 1px;
    border: none;
    border-radius: 4px;
    cursor: pointer;
    margin:4px;
    transition: background 0.3s ease;
}

.myButton:hover {
    background: #357abd;
}


.filtrosBusqueda td {
    padding: 2px 3px;
}



      </style>
>>>>>>> ce512ea5025986278b466c560a9eb19289102916
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%" >
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr class="filtrosBusqueda">
    <td align="center">
<<<<<<< HEAD
        <table style="width:80%;" class="filtrosBusqueda">
=======
        <table style="width:50%;" class="filtrosBusqueda">
>>>>>>> ce512ea5025986278b466c560a9eb19289102916
            <tr>
                <td>
                    <asp:Label ID="lblBusNumRad" runat="server" Text="Núm radicado:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="120px" />
                </td>
                <td>
                    <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="120px" />
                </td>
                <td>
                    <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha inicio:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusFecIni" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="140px" />
                </td>
                <td>
                    <asp:Label ID="lblBusFecFF" runat="server" Text="Fecha F&F:" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtBusFecFF" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="140px" />
<<<<<<< HEAD
                </td>          
                <td>
                    <asp:Label ID="lblEstado" runat="server" Text="Estado:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEstados" runat="server" CssClass="textBoxDatosIngreso" Width="160px"></asp:DropDownList>
                </td>
                <td>
                    <asp:Label ID="lblEPS" runat="server" Text="EPS:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEPS" runat="server" CssClass="textBoxDatosIngreso" Width="160px"></asp:DropDownList>
                </td>
                <td>
                    <asp:Label ID="lblOrigen" runat="server" Text="Contingencia:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlOrigen" runat="server" CssClass="textBoxDatosIngreso" Width="160px"></asp:DropDownList>
                </td>
                <td colspan="4" align="center">
                    <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
                </td>
                 <td colspan="4" align="center">
=======
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Label ID="lblEstado" runat="server" Text="Estado:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEstados" runat="server" CssClass="form-control" Width="160px"></asp:DropDownList>
                </td>
                <td>
                    <asp:Label ID="lblEPS" runat="server" Text="EPS:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEPS" runat="server" CssClass="form-control" Width="160px"></asp:DropDownList>
                </td>
                <td>
                    <asp:Label ID="lblOrigen" runat="server" Text="Origen:" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlOrigen" runat="server" CssClass="form-control" Width="160px"></asp:DropDownList>
                </td>
            </tr>
            <tr>
                <td colspan="4" align="center">
                    <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
>>>>>>> ce512ea5025986278b466c560a9eb19289102916
                    <asp:Button ID="btnLimpiar" runat="server" Text="Borrar filtros" CssClass="myButton" />
                </td>
            </tr>
        </table>
    </td>
</tr>

       <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla" DataKeyNames="NUMRAD" 
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="17" Width="80%" AllowPaging="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="NUMRAD" HeaderText="NUMRAD" SortExpression="NUMRAD" Visible="False" />
                        <asp:BoundField DataField="NIT" HeaderText="Nit">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NO_RADICACION" HeaderText="Número radicado">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Número identificación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="Nombres">
                        <HeaderStyle HorizontalAlign="Center" />
                        <ItemStyle HorizontalAlign="Center" CssClass="nowrap-text" />
                    </asp:BoundField>

                        <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="Fecha inicio" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="Fecha final" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="Días">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECRECEMP" HeaderText="Fecha empresa" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECINCEPS" HeaderText="Fecha Radicacion" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="DIAGNOSTICO" HeaderText="Diagnóstico">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="DESCRIPCION_TIPO_CONTINGENCIA" HeaderText="Contingencia">
                         <HeaderStyle HorizontalAlign="Center" />
                         <ItemStyle HorizontalAlign="Center" />
                     </asp:BoundField>
                           <asp:BoundField DataField="NOMBRE_ENTIDAD" HeaderText="Entidad">
                        <HeaderStyle HorizontalAlign="Center" />
                        <ItemStyle HorizontalAlign="Center" CssClass="nowrap-text" />
                    </asp:BoundField>
                        <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="Estado incapacidad">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALINC" HeaderText="Valor incapacidad" DataFormatString="{0:n0}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                     
                        <asp:TemplateField HeaderText="Pdf">
    <ItemTemplate>
       <asp:ImageButton ID="UnirYDescargarPdfs" runat="server" 
    AlternateText="Seleccionar" 
    ImageAlign="Middle" 
    CssClass="imagenGrilla" 
    ImageUrl="~/Imagenes/pdf.png" 
    ToolTip="Seleccionar" 
    Height="15px" 
    OnClick="UnirYDescargarPdfs_Click"  
     Visible="false" />
    </ItemTemplate>
    <HeaderStyle HorizontalAlign="Center"/>
    <ItemStyle HorizontalAlign="Center" />
</asp:TemplateField>  
                           <asp:TemplateField HeaderText="Seleccionar">
       <ItemTemplate>
           <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
               ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttDetalleSeleccion_Click"  />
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


