<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ListadoCargaAutSinPago.aspx.vb" Inherits="Ffincap.ListadoCargaAutSinPago" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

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
    </style>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <table class="datagridListado" width="100%" >
        <tr width="50%">
            <td align="center">
                <asp:Label ID="lblBusNumRad" runat="server" Text="Núm radicado: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumRad" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                <asp:Label ID="lblBusFecIni" runat="server" Text="Fecha inicio: " CssClass="SeguFijoLabel" />
                <asp:TextBox ID="txtBusFecIni" runat="server" type="date" Format="yyyy-MM-dd" CssClass="textBoxDatosIngreso" Width="7%" />
                <asp:Label ID="lblEstado" runat="server" Text="estado: *" CssClass="SeguFijoLabel" />
                <asp:DropDownList ID="ddlEstado" runat="server" CssClass="textBoxDatosIngreso" Width="8%" />
                 <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso"  Width="100px" AutoPostBack="True" />
                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
            </td>            
        </tr>
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td align="center"> 
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4" CssClass="Grilla" DataKeyNames="ID" 
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="20" Width="80%" AllowPaging="True" AllowSorting="True" 
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="ID" HeaderText="ID" SortExpression="ID" Visible="False" />
                        <asp:BoundField DataField="NO_RADICACION" HeaderText="Número radicación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NIT" HeaderText="Nit">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Identificación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="Fecha inicio" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="Fecha fin" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="ESTADO_CARGA" HeaderText="Estado carga">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECUSUARIOCARGA" HeaderText="Fecha carga" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:TemplateField HeaderText="Corregir prorroga">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttCorregirProrroga" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCorregirProrroga_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                        <asp:TemplateField HeaderText="Cargar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttCargar" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttCargar_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField>
                        <asp:TemplateField HeaderText="Eliminar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttEliminar" runat="server" AlternateText="Seleccionar" ImageAlign="Middle" CssClass="imagenGrilla" 
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Seleccionar" Height="15px" OnClick = "imgbttEliminar_Click"  />
                            </ItemTemplate>
                            <HeaderStyle HorizontalAlign="Center"/>
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:TemplateField> 
                        <asp:TemplateField>
                        <HeaderTemplate>
                            <asp:CheckBox ID="chkSeleccionarTodos" runat="server" onclick="seleccionarTodos(this)" />
                        </HeaderTemplate>
                        <ItemTemplate>
                            <asp:CheckBox ID="chkSeleccionar" runat="server" />
                        </ItemTemplate>
                        <HeaderStyle HorizontalAlign="Center" />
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
            <td colspan="2" style="text-align: center;">
                <asp:Button ID="btnCargar" runat="server" Text="Cargar" CssClass="miBoton btnRegistrar"/>
                <asp:Button ID="btnEliminarSeleccionados" runat="server" Text="Eliminar seleccionados" CssClass="miBoton btnEliminar" />
                <asp:Button ID="btnActualizar" runat="server" Text="Actualizar" CssClass="miBoton btnRegistrar" style="background: #1AAD00;" Visible="false" />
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
        <tr>
            <td>
                <asp:HiddenField ID="hdfId" runat="server" Value="0" />
                <asp:HiddenField ID="hdfIdsSeleccionados" runat="server" Value="" />
                <asp:HiddenField ID="hdfNumRadicado" runat="server" Value="0" />
                <asp:HiddenField ID="hdfNumIdentificacion" runat="server" Value="0" />
                <asp:HiddenField ID="hdfFecInicio" runat="server" Value="0" />
                <asp:HiddenField ID="hdfNit" runat="server" Value="0" />
            </td>
        </tr>
    </table>
    <div id="myModal" class="modal" style="display: none;" runat="server">
        <div class="modal-content">
            <h2 id="tituloModal" style="text-align: center;" runat="server"></h2>
            &nbsp;
            <hr class="hrModal"/>
            <br />
            <p id="textoContenModal" runat="server"></p>
            &nbsp;
            <hr class="hrModal"/>
            <br />
            <asp:Button ID="btnAceptar" runat="server" Text="Aceptar" CssClass="miBoton btnRegistrar" />
            <asp:Button ID="btnCerrarModal" runat="server" Text="Cancelar" CssClass="miBoton btnEliminar" />
        </div>
    </div> 
    <script type="text/javascript">
    function seleccionarTodos(chkHeader) {
        var grid = document.getElementById('<%= grdConfi.ClientID %>');
        var checkboxes = grid.querySelectorAll("input[type='checkbox']");
        checkboxes.forEach(function (c) {
            if (c.id.indexOf('chkSeleccionarTodos') === -1) {
                c.checked = chkHeader.checked;
            }
        });
    }
    </script>
</asp:Content>
