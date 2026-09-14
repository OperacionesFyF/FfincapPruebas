<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarValPosibleExiste.aspx.vb" Inherits="Ffincap.RegistrarValPosibleExiste" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <div class="SegundaCajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">&nbsp;INCAPACIDAD A CARGAR SIENDO UNA POSIBLE EXISTE</h2>
        </div>

        <table id="tblExcepcion"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumRadicadoPosExi" runat="server" Text="Número radicado:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumRadicadoPosExi" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumIdentificacionPosExi" runat="server" Text="Núm. identificación:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumIdentificacionPosExi" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNitPosExi" runat="server" Text="Nit:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNitPosExi" runat="server"  CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNombrePosExi" runat="server" Text="Nombre:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNombrePosExi" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiagnosticoPosExi" runat="server" Text="Diagnóstico:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtDiagnosticoPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFFPosExi" runat="server" Text="Fecha F & F:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFFPosExi" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecIniciaPosExi" runat="server" Text="Fecha inicia:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecIniciaPosExi" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFinalPosExi" runat="server" Text="Fecha final:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFinalPosExi" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiasIncPosExi" runat="server" Text="Dias incapacidad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDiasIncPosExi" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>    

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblOriEnfermedadPosExi" runat="server" Text="Origen enfermedad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtOriEnfermedadPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoContinPosExi" runat="server" Text="Tipo contingencia:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoContinPosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoAtePosExi" runat="server" Text="Tipo atención:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoAtePosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
            </tr> 

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTramitePosExi" runat="server" Text="Trámite:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTramitePosExi" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
            </tr> 
        </table>
    </div>

    <div class="SegundaCajaOpaca">
        <div class="fila-completa" id="titulo-caja-dos">
            <h2 class="titulo-form">&nbsp;INCAPACIDAD REGISTRADA EN EL SISTEMA</h2>
        </div>

        <table id="tblExcepcionDos"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumRadicado" runat="server" Text="Número radicado:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumRadicado" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNumIdentificacion" runat="server" Text="Núm. identificación:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNumIdentificacion" runat="server" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNit" runat="server" Text="Nit:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNit" runat="server"  CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblNombre" runat="server" Text="Nombre:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtNombre" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiagnostico" runat="server" Text="Diagnóstico:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtDiagnostico" runat="server" CssClass="textBoxIngresoDatos" Enabled="False"/>
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFF" runat="server" Text="Fecha F & F:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFF" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecInicia" runat="server" Text="Fecha inicia:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecInicia" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblFecFinal" runat="server" Text="Fecha final:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtFecFinal" runat="server" type="date" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblDiasInc" runat="server" Text="Dias incapacidad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox ID="txtDiasInc" runat="server" type="text" CssClass="SeguTextBoxIngresoDatos" Enabled="False" />
                </td>
            </tr>    

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblOriEnfermedad" runat="server" Text="Origen enfermedad:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtOriEnfermedad" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoContin" runat="server" Text="Tipo contingencia:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoContin" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTipoAte" runat="server" Text="Tipo atención:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTipoAte" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
            </tr> 

            <tr >
                <td class="primeraColumna" width="13%">
                    <asp:Label ID="lblTramite" runat="server" Text="Trámite:" CssClass="SeguFijoLabel"/>
                </td>
                <td width="21%">
                    <asp:TextBox class="seleccion" ID="txtTramite" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" />
                </td>
            </tr> 

            <tr>
                <td colspan="2">
                    <asp:Button ID="btnRegistrar" runat="server" Text="Nueva" CssClass="miBoton btnRegistrar" />
                    <asp:Button ID="btnRepetida" runat="server" Text="Repetida" CssClass="miBoton btnRegistrar" Style="background-color: #1AAD00" />
                    <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar" Visible="false" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:HiddenField ID="hdfId" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNumeroIdenti" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfFecIni" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfDiasIncap" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfDiagnostico" runat="server" Value="0" />
                    <asp:HiddenField ID="hdfNit" runat="server" Value="0" />
                </td>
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

</asp:Content>


