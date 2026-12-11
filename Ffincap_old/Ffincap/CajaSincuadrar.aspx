<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="CajaSincuadrar.aspx.vb" Inherits="Ffincap.CajaSincuadrar" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>
<style>
    /* Contenedor principal */
    .contenedorCentro {
        display: flex;
        justify-content: center;
        align-items: center;
        width: 100%;
    }

    /* Caja del formulario */
    .cajaOpaca {
        width: 90% !important;
        max-width: 1200px !important;
        box-sizing: border-box;
        background: #f4f4f4;
        border-radius: 8px;
        padding: 20px;
        box-shadow: 0 4px 15px rgba(0,0,0,0.2);
        margin-bottom: 20px;
    }

    /* Título del modal */
    .titulo-form {
        text-align: center;
        margin-bottom: 20px;
        font-size: 1.2rem;
        color: #333;
        border-bottom: 2px solid #ccc;
        padding-bottom: 10px;
    }

    /* Grid para los campos del formulario */
    .form-grid {
        display: grid;
        grid-template-columns: repeat(3, 1fr); /* 3 columnas en escritorio */
        gap: 15px;
        margin-bottom: 20px;
    }

    /* Estilos para cada grupo de campo (Label + Input) */
    .form-group {
        display: flex;
        flex-direction: column;
        text-align: left;
    }

    .form-group label {
        font-weight: bold;
        margin-bottom: 5px;
        font-size: 0.9rem;
        color: #555;
    }

    /* Ajuste de los inputs para que ocupen todo el ancho */
    .form-group input[type="text"],
    .form-group input[type="date"],
    .form-group select,
    .form-group .textBoxDatosIngreso {
        width: 100% !important;
        padding: 8px;
        border: 1px solid #ccc;
        border-radius: 4px;
        box-sizing: border-box;
        height: 35px;
    }

    /* Contenedor de botones */
    .acciones-form {
        display: flex;
        justify-content: center;
        gap: 15px;
        margin-top: 20px;
        padding-top: 15px;
        border-top: 1px solid #ddd;
    }

    /* Estilos de botones */
    .miBoton, .btnAccion {
        padding: 8px 20px;
        border: none;
        border-radius: 4px;
        cursor: pointer;
        font-weight: bold;
        transition: background 0.3s;
    }
    .btnGuardarCaja { background-color: #28a745; color: white; }
    .btnGuardarCaja:hover { background-color: #218838; }
    .miBoton[text="Cancelar"] { background-color: #dc3545; color: white; }
    .btnRegistrar { background-color: #007bff; color: white; }

    /* ===== MODAL OVERLAY ===== */
    .modal-overlay {
        position: fixed;
        top: 0; left: 0;
        width: 100%; height: 100%;
        background: rgba(0, 0, 0, .6);
        z-index: 1000;
    }

    /* Ajuste del modal cuando está activo */
    .cajaOpaca.modal-edicion {
        position: fixed !important;
        top: 50%;
        left: 50%;
        transform: translate(-50%, -50%);
        width: 85% !important;
        max-height: 90vh;
        overflow-y: auto;
        z-index: 1001;
        box-shadow: 0 10px 40px rgba(0, 0, 0, .5);
        background: #fff;
    }

    /* Responsivo para tablets y móviles */
    @media (max-width: 900px) {
        .cajaOpaca, .cajaOpaca.modal-edicion {
            width: 95% !important;
        }
        .form-grid {
            grid-template-columns: repeat(2, 1fr); /* 2 columnas */
        }
    }
    @media (max-width: 600px) {
        .form-grid {
            grid-template-columns: 1fr; /* 1 columna */
        }
    }
    /* 1 columna */
                .cajaFiltro {
                width: 90%;
                max-width: 1200px;
                box-sizing: border-box;
                background: #f4f4f4;
                border-radius: 8px;
                padding: 15px 20px;
                box-shadow: 0 4px 15px rgba(0,0,0,0.2);
                margin: 0 auto 20px auto;
            }
            .cajaFiltro .titulo-form { font-size: 1rem; margin-bottom: 12px; }
            .form-grid-4 {
                display: grid;
                grid-template-columns: repeat(4, 1fr);
                gap: 15px;
            }
            .btnBuscar  { background-color: #007bff; color: white; }
            .btnLimpiar { background-color: #6c757d; color: white; }
            .btnExcel   { background-color: #217346; color: white; }
            @media (max-width: 900px) { .form-grid-4 { grid-template-columns: repeat(2, 1fr); } }
            @media (max-width: 600px) { .form-grid-4 { grid-template-columns: 1fr; } }

</style>
</asp:Content>

<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server" >
    <div class="contenedorCentro">
        <div id="overlayEdicion" runat="server" visible="false" class="modal-overlay"></div>
        
        <div id="cajaForm" runat="server" class="cajaOpaca" >
            <div class="fila-completa" id="titulo-caja">
                <h2 class="titulo-form">Reporte sin soporte EPS</h2>
            </div>

            <!-- Tabla excepcion (si la necesitas para algo, sino puedes quitarla) -->
            <table id="tblExcepcion"  runat="server" width="100%">
                <tr>
                    <td>&nbsp;</td>
                </tr>
            </table>

            <!-- FORMULARIO REDISEÑADO CON GRID -->
            <div class="form-grid">
                <div class="form-group">
                    <asp:Label ID="lblEPS" runat="server" Text="Eps: *" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEPS" runat="server" CssClass="textBoxDatosIngreso" AutoPostBack="True" />
                </div>
                <div class="form-group">
                    <asp:Label ID="lblArl" runat="server" Text="Arl: *" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlARL" runat="server" CssClass="textBoxDatosIngreso" AutoPostBack="True" />
                </div>
                <div class="form-group">
                    <asp:Label ID="lblEmpresa" runat="server" Text="Empresa: *" CssClass="SeguFijoLabel" />
                    <asp:DropDownList ID="ddlEMPRESA" runat="server" CssClass="textBoxDatosIngreso" AutoPostBack="True" />
                </div>
                <div class="form-group">
                    <asp:Label ID="lblFechaPago" runat="server" Text="Fecha Pago: *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtFechaPago" runat="server" type="date" CssClass="textBoxDatosIngreso" AutoPostBack="True" />
                </div>
                <div class="form-group">
                    <asp:Label ID="lblValor" runat="server" Text="Valor *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtValor" AutoPostBack="True" runat="server" CssClass="textBoxDatosIngreso" />
                    <asp:DropDownList ID="ddlValor" runat="server" CssClass="textBoxDatosIngreso" AutoPostBack="True" Visible="False" />
                </div>
                <div class="form-group">
                    <asp:Label ID="lblRecibocaja" runat="server" Text="Recibo caja: *" CssClass="SeguFijoLabel" />
                    <asp:TextBox ID="txtRecibocaja" AutoPostBack="True" runat="server" CssClass="textBoxDatosIngreso" />
                </div>
            </div>

            <!-- BOTONES PRINCIPALES -->
            <div class="acciones-form">
                <asp:Button ID="btnGuardarCaja" runat="server" Text="Ingresar" CssClass="miBoton btnGuardarCaja" />
                <asp:Button ID="btnCancelar" runat="server" Text="Cancelar" CssClass="miBoton" Visible="false" CausesValidation="false" />
            </div>

            <!-- CAMPOS OCULTOS Y RESULTADOS (Visibles solo bajo ciertas condiciones) -->
            <div class="form-grid" style="margin-top: 20px;">
                <div class="form-group">
                   <asp:Label ID="lblTotalLeidas" runat="server" Text="Total leidas:" CssClass="fijoLabel" Visible="false" />
                   <asp:TextBox ID="txtTotalLeidas" runat="server" CssClass="textBoxDatosIngreso" Enabled="false" Visible="false" />
                </div>
                <div class="form-group">
                   <asp:Label ID="lblNumCargaExitosa" runat="server" Text="Cargadas exitosamente:" CssClass="fijoLabel" Visible="false" />
                   <asp:TextBox ID="txtNumCargaExitosa" runat="server" CssClass="textBoxDatosIngreso" Enabled="false" Visible="false" />
                </div>
                <div class="form-group">
                   <asp:Label ID="lblNumCargaError" runat="server" Text="No cargadas:" CssClass="fijoLabel" Visible="false" />
                   <asp:TextBox ID="txtNumCargaError" runat="server" CssClass="textBoxDatosIngreso" Enabled="false" Visible="false" />
                </div>
                <div class="form-group">
                   <asp:Label ID="lblNumRadCargaError" runat="server" Text="Número Radicado no cargadas:" CssClass="fijoLabel" Visible="false" />
                   <asp:TextBox ID="txtNumRadCargaError" runat="server" CssClass="textBoxDatosIngreso" Enabled="false" Visible="false" />
                </div>
            </div>

            <div style="text-align: center; margin-top: 15px;">
                <asp:Button ID="btnResultado" runat="server" Text="Resultado" CssClass="miBoton btnRegistrar" Visible="false"/>
            </div>

            <!-- MENSAJES DE ALERTA -->
            <div style="margin-top: 15px; text-align: center;">
                <div style="margin-bottom: 5px;">
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false"/>
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false"/>
                </div>
                <div style="margin-bottom: 5px;">
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
                </div>
                <div>
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
                </div>
            </div>
        </div>
    </div>

    <!-- BUSCADOR -->
<div class="cajaFiltro">
    <h2 class="titulo-form">Buscar recibo</h2>
    <div class="form-grid-4">
        <div class="form-group">
            <asp:Label ID="lblFiltroEmpresa" runat="server" Text="Empresa:" CssClass="SeguFijoLabel" />
            <asp:DropDownList ID="ddlFiltroEmpresa" runat="server" CssClass="textBoxDatosIngreso" />
        </div>
        <div class="form-group">
            <asp:Label ID="lblFiltroEntidad" runat="server" Text="Entidad (EPS/ARL):" CssClass="SeguFijoLabel" />
            <asp:DropDownList ID="ddlFiltroEntidad" runat="server" CssClass="textBoxDatosIngreso" />
        </div>
        <div class="form-group">
            <asp:Label ID="lblFiltroFecha" runat="server" Text="Fecha pago:" CssClass="SeguFijoLabel" />
            <asp:TextBox ID="txtFiltroFecha" runat="server" type="date" CssClass="textBoxDatosIngreso" />
        </div>
        <div class="form-group">
            <asp:Label ID="lblFiltroValor" runat="server" Text="Valor:" CssClass="SeguFijoLabel" />
            <asp:TextBox ID="txtFiltroValor" runat="server" CssClass="textBoxDatosIngreso" placeholder="Ej: 73.273,50" />
        </div>
    </div>
    <div class="acciones-form">
        <asp:Button ID="btnBuscar" runat="server" Text="Buscar" CssClass="miBoton btnBuscar" CausesValidation="false" />
        <asp:Button ID="btnLimpiar" runat="server" Text="Limpiar" CssClass="miBoton btnLimpiar" CausesValidation="false" />
        <asp:Button ID="btnExcel" runat="server" Text="Descargar Excel" CssClass="miBoton btnExcel" CausesValidation="false" />
    </div>
</div>

    <!-- GRILLA DE DATOS -->
    <table class="datagridListado" width="100%" >
        <tr>
            <td align="center">
                <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="9" CssClass="Grilla"
                    ForeColor="#333333"  GridLines="None" ShowFooter="True" PageSize="5" Width="90%" AllowPaging="True"
                    OnPageIndexChanging="grdConfi_PageIndexChanging"
                    OnRowCommand="grdConfi_RowCommand">
                    <AlternatingRowStyle CssClass="alt" />
                    <Columns>
                        <asp:BoundField DataField="RECIBO_CAJA" HeaderText="RECIBO CAJA">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NIT" HeaderText="NIT" DataFormatString="{0:n0}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="NOMBRE_ENTIDAD" HeaderText="NOMBRE ENTIDAD">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="FECHA_PAGO" HeaderText="FECHA PAGO" DataFormatString="{0:dd/MM/yyyy}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>
                        <asp:BoundField DataField="VALOR_PAGADO" HeaderText="VALOR PAGADO" DataFormatString="{0:N2}">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                        </asp:BoundField>

                        <asp:TemplateField HeaderText="Acciones">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                            <ItemTemplate>
                                <asp:Button ID="btnEditar" runat="server"
                                    Text="Editar"
                                    CssClass="miBoton btnAccion"
                                    CommandName="Editar"
                                    CommandArgument='<%# Eval("RECIBO_CAJA") %>' />
                                <asp:Button ID="btnEliminar" runat="server"
                                    Text="Eliminar"
                                    CssClass="miBoton btnAccion"
                                    CommandName="Eliminar"
                                    CommandArgument='<%# Eval("RECIBO_CAJA") %>'
                                    OnClientClick="return confirm('¿Está seguro de eliminar este registro?');" />
                            </ItemTemplate>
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
            <td colspan="6">
                <asp:Image ID="imgErrorDos" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="25px" Visible="false" />
                <asp:Label ID="lblErrorDos" runat="server" CssClass="errorPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgAdvertenciaDos" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" Height="20px" Visible="false" />
                <asp:Label ID="lblAdvertenciaDos" runat="server" CssClass="advertenciaPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="imgExitoDos" runat="server" ImageUrl="~/Imagenes/exito.png" Height="20px" Visible="false" />
                <asp:Label ID="lblExitoDos" runat="server" CssClass="exitoPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
    </table>
</asp:Content>