<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarCorrecProrroga.aspx.vb" Inherits="Ffincap.RegistrarCorrecProrroga" %>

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
        }

    </script>
      <style type="text/css">
     .modal-overlay {
  display: none;
  position: fixed;
  z-index: 9999;
  left: 0; top: 0;
  width: 100%; height: 100%;
  background-color: rgba(0,0,0,0.5);
  justify-content: center;
  align-items: center;
}
.modal-overlay.active {
  display: flex;
}
.modal-box {
  background-color: white;
  padding: 20px;
  width: 400px;
  max-width: 90%;
  border-radius: 10px;
  box-shadow: 0 0 10px rgba(0,0,0,0.3);
  animation: fadeIn 0.3s ease-in-out;
}
.modal-header {
  display: flex;
  justify-content: space-between;
  align-items: center;
  font-size: 18px;
  font-weight: bold;
}
.modal-close {
  cursor: pointer;
  font-size: 24px;
  color: #888;
}
.modal-body {
  padding: 16px;
  font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
  background-color: #f8f9fa;
  border-top: 1px solid #dee2e6;
  border-bottom: 1px solid #dee2e6;
}
.modal-body textarea.form-control {
  width: 80%;
  min-height: 60px;
  padding: 12px 14px;
  font-size: 15px;
  font-family: 'Segoe UI', sans-serif;
  color: #333;
  background-color: #fff;
  border: 1px solid #ccc;
  border-radius: 10px;
  box-shadow: inset 0 1px 3px rgba(0,0,0,0.1);
  transition: border-color 0.2s ease, box-shadow 0.2s ease;
  resize: vertical;
}
.modal-body textarea.form-control:focus {
  border-color: #007bff;
  outline: none;
  box-shadow: 0 0 0 3px rgba(0,123,255,0.2);
}
.modal-body textarea.form-control::placeholder {
  color: #999;
  font-style: italic;
}
.modal-footer {
  margin-top: 15px;
  text-align: right;
}
.btn {
  padding: 8px 16px;
  border: none;
  border-radius: 6px;
  cursor: pointer;
}
.btn-primary {
  background-color: #007bff;
  color: white;
}
.btn-secondary {
  background-color: #6c757d;
  color: white;
  margin-left: 10px;
}
@keyframes fadeIn {
  from { opacity: 0; transform: translateY(-20px); }
  to { opacity: 1; transform: translateY(0); }
}
    .BotonModerno {
        background-color: #e74c3c;
        color: white;
        border: none;
        padding: 6px 10px;
        font-size: 16px;
        font-family: Arial, sans-serif;
        border-radius: 8px;
        cursor: pointer;
        transition: background-color 0.3s ease, transform 0.2s ease;
        display: inline-flex;
        align-items: center;
        gap: 10px;
    }
    .BotonModerno:hover {
        background-color: #c0392b;
        transform: scale(1.05);
    }
    .BotonModerno i {
        font-size: 18px;
    }
    /* === TABLAS DE DATOS (HISTÓRICO, ETC.) === */
.modern-grids {
    width: 90%;
    margin: 25px auto;
    border-collapse: collapse;
    font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
    box-shadow: 0 2px 8px rgba(0,0,0,0.1);
    background: #fff;
    border-radius: 10px;
    overflow: hidden;
}

.modern-grids th {
    background-color: #3498db;
    color: white;
    font-weight: 600;
    padding: 12px;
    text-transform: uppercase;
    letter-spacing: 0.04em;
}

.modern-grids td {
    padding: 10px 14px;
    border-bottom: 1px solid #eee;
    font-size: 13px;
}

.modern-grids tr:hover {
    background-color: #f8faff;
    transition: 0.2s ease;
}

.SegundaCajaOpacaA {
    background-color: #f7f9fc;
    padding: 40px 50px;
    border-radius: 16px;
    box-shadow: 0 4px 14px rgba(0, 0, 0, 0.08);
    width: 70%;
    max-width: 1200px;
    margin: 40px auto; 
    display: flex;
    flex-direction: column;
    align-items: center; 
}

        .primeraColumna {
        text-align:center;
        }
.titulo-moderno {
  text-align: center;
  font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
  font-weight: 700;
  font-size: 1rem;
  color: #2c3e50;
  margin-bottom: 0.5rem;
  width: 100%;       
  position: relative;
}

.titulo-moderno::after {
  content: "";
  display: block;
  width: 80px;
  height: 4px;
  background-color: #3498db;
  margin: 0.5rem auto 0; 
  border-radius: 2px;
}
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="cajaOpaca">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">CORRECCIÓN DE PRORROGA</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNumRadicacion" runat="server" Text="Número radicación: " CssClass="fijoLabel"/>
                </td>
                <td>
                    <asp:TextBox ID="txtNumRadicacion" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNumRadicacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblNit" runat="server" Text="Nit: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtNit" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorNit" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblIdentificacion" runat="server" Text="Identificación: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtIdentificacion" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorIdentificacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblFecInicio" runat="server" Text="Fecha inicio: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtFecInicio" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorFecInicio" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblFecFinal" runat="server" Text="Fecha final: " CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtFecFinal" runat="server" CssClass="textBoxIngresoDatos" Enabled="false" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorFecFinal" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblProrroga" runat="server" Text="Prorroga: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:DropDownList class="seleccion" ID="ddlProrroga" type="text" runat="server" CssClass="textBoxIngresoDatos">
                        <asp:ListItem Text="N" Value="N" />
                        <asp:ListItem Text="S" Value="S" />
                    </asp:DropDownList>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorProrroga" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td colspan="2">
                  <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar"  />
                    <asp:Button ID="btnRegistrar" runat="server" Text="Registrar" CssClass="miBoton btnRegistrar" />
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
            <tr>
                <td>
                    <asp:HiddenField ID="hdfEstado" runat="server" Value="" />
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
        <div class="d-flex justify-content-center w-100 flex-column align-items-center">
    <br />
    <div id="toggleContainer" style="cursor: pointer;" onclick="toggleGrid()">
        <h1 class="titulo-moderno">
            HISTORIAL INCAPACIDADES
            <span id="toggleIcon" style="font-size: 20px;">▼</span>
        </h1>
    </div>
    <br />
    <div id="gridContainer">
       <asp:GridView 
    ID="gvContabilidad" 
    runat="server" 
    CssClass="modern-grids"
    GridLines="None"
    AutoGenerateColumns="False"
    ShowFooter="True"
    style="margin: 0 auto; width: auto;">

            <Columns>
               <asp:BoundField DataField="NO_RADICACION" HeaderText="NO_RADICACION" />
               <asp:BoundField DataField="DIAGNOSTICO" HeaderText="DIAG" />           
               <asp:BoundField DataField="VALINC" HeaderText="Valor" DataFormatString="{0:N0}" />
               <asp:BoundField DataField="FECHA_INICIO_INCAPACIDAD" HeaderText="FECHA INICIO" DataFormatString="{0:dd/MM/yyyy}" />
               <asp:BoundField DataField="FECHA_FIN_INCAPACIDAD" HeaderText="FECHA FIN" DataFormatString="{0:dd/MM/yyyy}" /> 
               <asp:BoundField DataField="FECHA_RECEPCION" HeaderText="FECHA RECEPCION" DataFormatString="{0:dd/MM/yyyy}" />
               <asp:BoundField DataField="DIAS_INCAPACIDAD" HeaderText="DIAS" />
               <asp:BoundField DataField="ESTADO_INCAPACIDAD" HeaderText="ESTADO" />
               <asp:BoundField DataField="VALAPR" HeaderText="VALOR PAGADO" />
            </Columns>
        </asp:GridView>
    </div>
</div>

    <script type="text/javascript">
        function validarVacio(inputElement, labelError, mensaje) {
            const errorElement = document.getElementById(labelError);
            const inputValue = inputElement.value.trim();
            if (inputValue !== '') {
                errorElement.textContent = '';
            } else {
                errorElement.textContent = mensaje;
            }
        }

        function toggleGrid() {
            var grid = document.getElementById('gridContainer');
            var icon = document.getElementById('toggleIcon');
            if (grid.style.display === 'none') {
                grid.style.display = 'block';
                icon.textContent = '▼';
            } else {
                grid.style.display = 'none';
                icon.textContent = '►';
            }
        }
</script>
</asp:Content>



