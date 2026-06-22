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

        /* ===== MODAL STYLES ===== */
        .modal-overlay {
            display: none;
            position: fixed;
            top: 0; left: 0;
            width: 100%; height: 100%;
            background: rgba(0,0,0,0.5);
            z-index: 9999;
            justify-content: center;
            align-items: center;
        }
        .modal-overlay.show {
            display: flex;
        }
        .modal-box {
            background: #fff;
            border-radius: 8px;
            padding: 30px;
            width: 500px;
            max-width: 95%;
            box-shadow: 0 4px 20px rgba(0,0,0,0.3);
            position: relative;
        }
        .modal-title {
            font-size: 16px;
            font-weight: bold;
            margin-bottom: 20px;
            color: #333;
            border-bottom: 1px solid #ddd;
            padding-bottom: 10px;
        }
        .modal-field {
            display: flex;
            align-items: center;
            margin-bottom: 12px;
            gap: 10px;
        }
        .modal-field label {
            width: 160px;
            font-size: 13px;
            color: #555;
            font-weight: bold;
            flex-shrink: 0;
        }
        .modal-field input[type=text] {
            flex: 1;
            padding: 6px 8px;
            border: 1px solid #ccc;
            border-radius: 4px;
            font-size: 13px;
        }
        .modal-field input[readonly] {
            background: #f5f5f5;
            color: #888;
        }
        .modal-footer {
            display: flex;
            justify-content: flex-end;
            gap: 10px;
            margin-top: 20px;
            border-top: 1px solid #ddd;
            padding-top: 15px;
        }
        .btn-modal-cerrar {
            padding: 7px 18px;
            background: #aaa;
            color: white;
            border: none;
            border-radius: 4px;
            cursor: pointer;
            font-size: 13px;
        }
        .btn-modal-cerrar:hover { background: #888; }
    </style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <%-- Hidden fields --%>
    <asp:HiddenField ID="hfNumeroIdent" runat="server" />

    <%-- ===== MODAL EDITAR EMPLEADO ===== --%>
    <div id="modalEditar" class="modal-overlay">
        <div class="modal-box">
            <div class="modal-title"> Modificar Empleado</div>

            <div class="modal-field">
                <label>N° Identificación:</label>
                <asp:TextBox ID="txtModalNumIdent" runat="server" CssClass="textBoxDatosIngreso" ReadOnly="True" Width="220px" />
            </div>
            <div class="modal-field">
                <label>Apellidos y Nombres:</label>
                <asp:TextBox ID="txtModalApellidosNombres" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
            </div>
            <div class="modal-field">
                <label>Teléfono:</label>
                <asp:TextBox ID="txtModalTelefono" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
            </div>
            <div class="modal-field">
                <label>Email:</label>
                <asp:TextBox ID="txtModalEmail" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
            </div>
            <div class="modal-field">
                <label>Email Jefe:</label>
                <asp:TextBox ID="txtModalEmailJefe" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
            </div>
            <div class="modal-field">
                <label>Identificación Jefe:</label>
                <asp:TextBox ID="txtModalIdentJefe" runat="server" CssClass="textBoxDatosIngreso" Width="220px" />
            </div>
            <div class="modal-field">
                <label>Activo:</label>
                <asp:TextBox ID="txtModalActivo" runat="server" CssClass="textBoxDatosIngreso" Width="60px" MaxLength="1" />
                <span style="font-size:11px; color:#888;">(S / N)</span>
            </div>

            <div class="modal-footer">
                <button type="button" class="btn-modal-cerrar" onclick="cerrarModal()">Cancelar</button>
                <asp:Button ID="btnActualizarModal" runat="server" Text="Guardar cambios"
                    CssClass="myButton" OnClick="btnActualizarModal_Click" />
            </div>
        </div>
    </div>

    <script type="text/javascript">
        function cerrarModal() {
            var m = document.getElementById('modalEditar');
            if (m) {
                m.classList.remove('show');
                m.style.display = '';
            }
        }
        // Cerrar al hacer clic fuera del cuadro
        document.addEventListener('click', function (e) {
            var modal = document.getElementById('modalEditar');
            if (modal && modal.classList.contains('show') && e.target === modal) {
                cerrarModal();
            }
        });
    </script>

    <table class="datagridListado" width="100%">
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr class="filtrosBusqueda">
            <td align="center">
                <asp:Panel ID="pnlFiltros" runat="server" DefaultButton="btnBusqueda">
                <table style="width:80%;" class="filtrosBusqueda">
                    <tr>
                        <td>
                            <asp:Label ID="lblBusNumIdent" runat="server" Text="Núm identificación:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtBusNumIdent" runat="server" CssClass="textBoxDatosIngreso" Width="120px" />
                        </td>
                        <td>
                            <asp:Label ID="lblApellidosN" runat="server" Text="Apellidos Nombres:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtApellidosN" runat="server" CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>
                        <td>
                            <asp:Label ID="lblEmail" runat="server" Text="Email:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtEmail" runat="server" CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>
                        <td>
                            <asp:Label ID="lblEmailJefe" runat="server" Text="EPS:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtEmailJefe" runat="server" CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>
                        <td>
                            <asp:Label ID="lblIdentificacionJefe" runat="server" Text="ESTADO:" CssClass="SeguFijoLabel" />
                            <asp:TextBox ID="txtIdentificacionJefe" runat="server" CssClass="textBoxDatosIngreso" Width="140px" />
                        </td>
                        <td style="vertical-align:bottom;">
                            <div class="contenedorBotones">
                                <asp:Button ID="btnBusqueda" runat="server" Text="Buscar" CssClass="myButton" />
                                <asp:Button ID="btnLimpiar" runat="server" Text="Borrar filtros" CssClass="myButton" />
                            </div>
                        </td>
                    </tr>
                </table>
                    </asp:Panel>

            </td>
        </tr>
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="4"
                    CssClass="Grilla" DataKeyNames="NUMERO_IDENTIFICACION"
                    ForeColor="#333333" GridLines="None" ShowFooter="True" PageSize="17"
                    Width="80%" AllowPaging="True"
                    OnPageIndexChanging="grdConfi_PageIndexChanging">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="NUMERO_IDENTIFICACION" Visible="False" />
                        <asp:BoundField DataField="NUMERO_IDENTIFICACION" HeaderText="Número identificación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="APELLIDOS_NOMBRES" HeaderText="Nombres">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" CssClass="nowrap-text" />
                        </asp:BoundField>
                        <asp:BoundField DataField="EMAIL" HeaderText="Email">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="EMAIL_JEFE" HeaderText="Email Jefe">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="IDENTIFICACION_JEFE" HeaderText="Ident. Jefe">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:TemplateField HeaderText="Editar">
                            <ItemTemplate>
                                <asp:ImageButton ID="imgbttDetalleSeleccion" runat="server"
                                    AlternateText="Editar" ImageAlign="Middle" CssClass="imagenGrilla"
                                    ImageUrl="~/Imagenes/seleccionar.png" ToolTip="Editar registro"
                                    Height="15px"
                                    CommandName="SeleccionarFila"
                                    CommandArgument='<%# DataBinder.Eval(Container.DataItem, "NUMERO_IDENTIFICACION") %>' />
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
        <tr><td>&nbsp;</td></tr>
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
        <tr><td>&nbsp;</td></tr>
    </table>
</asp:Content>