<%@ Page Title="Reporte Diario" Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ReporteIncapacidades.aspx.vb" Inherits="Ffincap.ReporteIncapacidades" %>
<%@ Register assembly="AjaxControlToolkit" namespace="AjaxControlToolkit" tagprefix="asp" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilosRe.css"/>

    
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div style="display: flex; justify-content: center; align-items: center; padding-top: 40px;">
        <div class="cajaOpaca">
            <div style="text-align: center; margin-bottom: 20px;">
                <h2 class="titulo-form">REPORTE INCAPACIDADES</h2>
            </div>

            <asp:ScriptManager ID="ScriptManager1" runat="server" EnableScriptGlobalization="True" />

            <table id="tblExcepcion" runat="server" style="margin: 0 auto; width: 100%;">
                <tr>
                   <td colspan="2">
                    <div class="filtros">
                        <asp:Label ID="lblFecha" runat="server" Text="Fecha Recepción desde:*" CssClass="fijoLabel" Format="yyyy-MM-dd"  />
                        <asp:TextBox ID="txtFechaInicial" runat="server"  TextMode="Date"  CssClass="textBoxDatosIngreso" />

                        <asp:Label ID="lblTAFechas" runat="server" Text="Hasta" CssClass="labelFijo"  Format="yyyy-MM-dd" />
                        <asp:TextBox ID="txtFechaFinal" runat="server"   TextMode="Date"  CssClass="textBoxDatosIngreso" />

                        <asp:Label ID="lblNumeroIdentificacion" runat="server" Text="Número identificación:" CssClass="labelFijo" />
                        <asp:TextBox ID="txtNumeroIdentificacion" runat="server" CssClass="textBoxDatosIngreso" />
                       
                        <asp:Button ID="btnBuscar" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" />
                    </div>
                </td>
                </tr>
         <tr>
    <td colspan="2">
        <asp:UpdatePanel ID="upReporte" runat="server" UpdateMode="Always">
            <ContentTemplate>
                <asp:Panel ID="pnlReporte" runat="server" Visible="false" CssClass="contenedorReporte">
                    <iframe id="ifrmReporte" runat="server" class="iframeReporte" frameborder="0"></iframe>
                </asp:Panel>
            </ContentTemplate>
        </asp:UpdatePanel>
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
    <script type="text/javascript">
    function aislarReporte(iframe) {
        try {
            var doc = iframe.contentDocument || iframe.contentWindow.document;
            var intentos = 0;

            // El ReportViewer tarda un momento en renderizar tras el async postback interno,
            // así que esperamos hasta que aparezca en el DOM del iframe.
            var intervalo = setInterval(function () {
                intentos++;
                var reporte = doc.querySelector('[id$="ReportViewer1"]');

                if (reporte || intentos > 40) { 
                    clearInterval(intervalo);
                    if (reporte) {
                        ocultarHermanos(doc, reporte);
                        doc.body.style.margin = '0';
                        doc.body.style.padding = '0';
                        doc.body.style.background = '#fff';
                    }
                }
            }, 250);
        } catch (e) {
            console.error('No se pudo aislar el reporte:', e);
        }
    }

    function ocultarHermanos(doc, elemento) {
        var nodo = elemento;
        while (nodo && nodo !== doc.body) {
            var padre = nodo.parentElement;
            if (padre) {
                Array.prototype.forEach.call(padre.children, function (hermano) {
                    if (hermano !== nodo) hermano.style.display = 'none';
                });
            }
            nodo = padre;
        }
    }
    </script>
</asp:Content>

