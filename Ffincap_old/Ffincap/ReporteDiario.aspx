<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ReporteDiario.aspx.vb" Inherits="Ffincap.ReporteDiario" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/forms.css"/>

    <script type="text/javascript">

        function validarVacio(inputElement, labelError, mensaje) {
            const errorElement = document.getElementById(labelError);
            const inputValue = inputElement.value.trim();

            if (inputValue !== '') {
                errorElement.textContent = '';
            } else {
                errorElement.textContent = mensaje;
            }
        };

        function validarArchivo() {
            var txtFecGenerar = document.getElementById("<%= txtFecGenerar.ClientID %>");
            var fecha = txtFecGenerar.value.trim();
            var valido = true;

            errorFecGenerar.style.display = "none";

            if (fecha !== '') {
                errorFecGenerar.textContent = '';
            } else {
                errorFecGenerar.textContent = mensaje;
                errorFecGenerar.style.display = "block";
                valido = false;
            }

            return valido;
        };

    </script>

</asp:Content>
<asp:Content ID="Content2" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <asp:ReportViewer ID="ReportViewer1" runat="server">
    </asp:ReportViewer>



    <div class="cajaOpaca" id="cajaGeneradora" runat="server">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">GENERAR ARCHIVO DIARIO DE INCAPACIDADES</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td class="primeraColumna" width="30%">
                    <asp:Label ID="lblFecGenerar" runat="server" Text="Fecha a generar: *" CssClass="fijoLabel"/>
                </td>
                <td width="69%">
                    <asp:TextBox ID="txtFecGenerar" runat="server" type="date" ClientIDMode="Static" CssClass="textBoxIngresoDatos" Width="98%" 
                    oninput="validarVacio(this, 'errorFecGenerar', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorFecGenerar', 'El campo es obligatorio')"
                    />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="25%">
                </td>
                <td width="25%">
                    <asp:Label Id="errorFecGenerar" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnGenerar" runat="server" Text="Generar" CssClass="miBoton btnRegistrar" />
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false"/>
                </td>
                <td>
                    <asp:Label ID="lblError" runat="server" CssClass="errorModificado" Visible="false"/>
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="advertenciaModificado" Visible="false" />
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblExito" runat="server" CssClass="exitoModificado" Visible="false" />
                </td>
            </tr>
        </table>
    </div>

    <table class="datagridListado" width="100%" >
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td align="center"> 
                <asp:GridView ID="GridView1" HeaderStyle-BackColor="#181861" HeaderStyle-ForeColor="White"
                runat="server" AutoGenerateColumns="false">
                <Columns>
                    <asp:BoundField DataField="R_NO_RADICACION" HeaderText="Número radicación">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>
                    <asp:BoundField DataField="R_FECHA_RECEPCION" HeaderText="Fecha F & F">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>
                    <asp:BoundField DataField="R_FECRECEMP" HeaderText="Fecha rec emp">
                            <HeaderStyle HorizontalAlign="Center" />
                            <ItemStyle HorizontalAlign="Center" />
                    </asp:BoundField>
                </Columns>
            </asp:GridView>

            </td>
        </tr>
        <tr>
            <td>&nbsp;</td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="Image1" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="25px" Visible="false" />
                <asp:Label ID="Label1" runat="server" CssClass="errorPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="Image2" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" Height="20px" Visible="false" />
                <asp:Label ID="Label2" runat="server" CssClass="advertenciaPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td colspan="6">
                <asp:Image ID="Image3" runat="server" ImageUrl="~/Imagenes/exito.png" Height="20px" Visible="false" />
                <asp:Label ID="Label3" runat="server" CssClass="exitoPersonalizado" Width="90%" Visible="false" />
            </td>
        </tr>
        <tr>
            <td>&nbsp;</td>
        </tr>
    </table>
</asp:Content>



