<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="RegistrarDocumentos.aspx.vb" Inherits="Ffincap.RegistrarDocumentos" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
<meta http-equiv="Content-Type" content="text/html; charset=utf-8"/>
        <title>Radicación de incapacidades</title>
    <style>
        html, body {
            margin: 0;
            padding: 0;
            background-color: #FFFFFF;
        }
        body {
            font-family: Arial, sans-serif;
        }
        .errorText {
            color: red;
            font-weight: bold;
            font-size: 11.5px;
        }

        .tabla-container {
            text-align: center;
        }

        table {
            border-collapse: collapse;
            width: 80%;
            background-color: #ffffff;
            box-shadow: 0 4px 8px rgba(0, 0, 0, 0.1);
            border-radius: 12px;
            overflow: hidden;
            margin: 20px auto; 
            font-size: 13px;
        }

        th, td {
            border: 1px solid #e6e6e6;
            text-align: left;
            padding: 10px;
        }

        th {
            background-color: #4CAF50;
            color: #ffffff;
            font-weight: bold;
            text-transform: uppercase;
        }

        tr:hover {
            background-color: #e2f4e2;
        }

    </style>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formExterno.css"/>
    <script type="text/javascript">

        function validarArchivo(input, errorUno, errorDos) {
            var archivo = input.files[0];

            errorUno.style.display = "none";
            errorDos.style.display = "none";

            if (archivo) {
                if (archivo.type === "application/pdf") {
                } else {
                    errorUno.style.display = "block";
                    input.value = "";
                }
            }
        }

    </script>
</head>
<body>
    
    <form id="form1" runat="server" class="container">
        <div class="header">
            <asp:Image ID="imgLogo" CssClass="imgLogo" runat="server" ImageUrl="~/Imagenes/emp/emp_sanignacio.png" />
        </div>
        <h3 class="text-center">Agregar documentos a su incapacidad</h3>
        <div class="form-group">
            <asp:Panel ID="mitFilaNumIdent" Runat="server" CssClass="mitadFila"  >
                <label for="lblNumIdentificacion">Número de identificación: *</label>
                <asp:TextBox ID="txtNumIdentificacion" runat="server" CssClass="ingresoDatos" type="text" /> 
            </asp:Panel>
            
            <asp:Panel ID="mitFilaTipoEntidad" Runat="server" CssClass="mitadFila" >
                <label id="lblNumRadWeb">Número de radicación web: *</label>
                <asp:TextBox ID="txtNumRadWeb" runat="server" CssClass="ingresoDatos" type="text" />
            </asp:Panel>
        </div>
        <p id="errorNumIdent" class="errorText" style="display: none;" >El número de identificación es obligatorio</p>
        <p id="errorNumRadWeb" class="errorText" style="display: none;" >El número de radición web es obligatorio</p>

        <asp:Panel ID="pnlMayor" runat="server" Visible="False">
            
            <p style="font-size: 13px;" >Los siguientes documentos hacen falta para poder gestionar su incapacidad, por favor adjuntelos en formato PDF, ya que es el único permitido.</p>

            <div class="tabla-container">
                <table>
                    <asp:Panel ID="pnlNombreColumnas" runat="server">
                        <tr>
                            <th style="text-align:center; width:35%">NOMBRE</th>
                            <th style="text-align:center; width:40%">ARCHIVO PDF</th>
                        </tr>
                    </asp:Panel>
                    <asp:Panel ID="pnlDocIncapMedica" runat="server" Visible="False">
                        <tr>
                            <td>Incapacidad / licencia médica</td>
                            <td><asp:FileUpload ID="fileIncapMedica" runat="server" accept=".pdf" onchange="validarArchivo(this,errorFormato,errorArchObliga)" /></td>
                        </tr>
                    </asp:Panel>
                    <asp:Panel ID="pnlDocRegisAtencion" runat="server" Visible="False">
                        <tr>
                            <td>Resumén de atención</td>
                            <td><asp:FileUpload ID="fileRegisAtencion" runat="server" accept=".pdf" onchange="validarArchivo(this,errorFormato,errorArchObliga)" /></td>
                        </tr>
                    </asp:Panel>
                    <asp:Panel ID="pnlDocFotoCedula" runat="server" Visible="False">
                        <tr>
                            <td>Fotocopia cédula</td>
                            <td><asp:FileUpload ID="fileFotoCedula" runat="server" accept=".pdf" onchange="validarArchivo(this,errorFormato,errorArchObliga)" /></td>
                        </tr>
                    </asp:Panel>
                    <asp:Panel ID="pnlDocRegisCivil" runat="server" Visible="False">
                        <tr>
                            <td>Registro civil de nacimiento</td>
                            <td><asp:FileUpload ID="fileRegisCivil" runat="server" accept=".pdf" onchange="validarArchivo(this,errorFormato,errorArchObliga)" /></td>
                        </tr>
                    </asp:Panel>
                    <asp:Panel ID="pnlDocIncapMedicaMadre" runat="server" Visible="False">
                        <tr>
                            <td>Incapacidad de la mamá / licencia médica de la mamá</td>
                            <td><asp:FileUpload ID="fileIncapMedicaMadre" runat="server" accept=".pdf" onchange="validarArchivo(this,errorFormato,errorArchObliga)" /></td>
                        </tr>
                    </asp:Panel>
                    <asp:Panel ID="pnlDocFurip" runat="server" Visible="False">
                        <tr>
                            <td>Furips (Formulario de accidentes de tránsito)</td>
                            <td><asp:FileUpload ID="fileFurip" runat="server" accept=".pdf" onchange="validarArchivo(this,errorFormato,errorArchObliga)" /></td>
                        </tr>
                    </asp:Panel>
                    <asp:Panel ID="pnlDatosOcultos" runat="server" Visible="False">
                        <tr>
                            <td>
                                <asp:HiddenField ID="hdfNumIden" runat="server" Value="" />
                                <asp:HiddenField ID="hdfNumRadWeb" runat="server" Value="" />
                                <asp:HiddenField ID="hdfCorreo" runat="server" Value="" />
                                <asp:HiddenField ID="hdfNombre" runat="server" Value="" />
                                <asp:HiddenField ID="hdfFecInicio" runat="server" Value="" />
                                <asp:HiddenField ID="hdfFecFinal" runat="server" Value="" />
                                <asp:HiddenField ID="hdfDiasIncap" runat="server" Value="" />
                                <asp:HiddenField ID="hdfTipoConting" runat="server" Value="" />
                                <asp:HiddenField ID="hdfEps" runat="server" Value="" />
                                <asp:HiddenField ID="hdfIncapMed" runat="server" Value="" />
                                <asp:HiddenField ID="hdfResumAten" runat="server" Value="" />
                                <asp:HiddenField ID="hdfFotoCedul" runat="server" Value="" />
                                <asp:HiddenField ID="hdfRegCivNac" runat="server" Value="" />
                                <asp:HiddenField ID="hdfFurips" runat="server" Value="" />
                                <asp:HiddenField ID="hdfIncapMedMad" runat="server" Value="" />
                                <asp:HiddenField ID="hdffecRadSis" runat="server" Value="" />
                            </td>
                        </tr>
                    </asp:Panel>
                </table>
            </div>
            <br />
            <p id="errorArchObliga" class="errorText" style="display: none;" >Todos los campos de archivos son obligatorios</p>
            <p id="errorFormato" class="errorText" style="display: none;" >Todos los archivos debe tener formato PDF</p>
            <br />
            <p style="font-size: 11px;line-height: 26px;font-weight: normal;" >Nota: Los anteriores documentos son para dar cumplimiento al Decreto 1427 de 2022, así como sus normas complementarias.</p>
            <div class="text-center">
                <asp:Label ID="lblMenEnviar" runat="server" Visible="false" style="font-size: 13px;line-height: 26px;font-weight: normal;" /><br />                                                                                                                                                                                                                                                                 
                <asp:Button ID="btnEnviar" runat="server" Text="Enviar" CssClass="botonEnviar" OnClientClick="return validarForm();" />
            </div>

        </asp:Panel>

        <asp:Panel ID="pnlConsulta" runat="server">
            <div class="text-center">
                <br />
                <asp:Label ID="lblMenConsulta" runat="server" Visible="false" style="font-size: 13px;line-height: 26px;font-weight: normal;" /><br /><br />
                <asp:Button ID="btnConsultar" runat="server" Text="Continuar" CssClass="botonEnviar" OnClientClick="return valNumIdentificacion();" />
                <br />
            </div>
        </asp:Panel>

        


    </form>

</body>
</html>
