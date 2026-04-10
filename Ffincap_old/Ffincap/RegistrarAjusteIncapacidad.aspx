<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="RegistrarAjusteIncapacidad.aspx.vb" Inherits="Ffincap.RegistrarAjusteIncapacidad" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">

    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>

</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">

    <div class="cajaOpaca">

        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">INFORMACIÓN DEL AJUSTE</h2>
        </div>
    
        <table id="tblExcepcion"  runat="server" width="100%">
            <tr >
                <td class="primeraColumna" width="15%">
                    <asp:Label ID="lblTotalDiasRecones" runat="server" Text="Número de días: *" CssClass="fijoLabel"/>
                </td>
                <td width="35%">
                    <asp:TextBox ID="txtTotalDiasRecones" runat="server" CssClass="textBoxIngresoDatos" 
                    oninput="validarVacio(this, 'errorNumDias', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorNumDias', 'El campo es obligatorio')"
                    />
                </td>
                <td class="primeraColumna" width="15%">
                    <asp:Label ID="lblTotalDiasRecon" runat="server" Text="Total días reconocidos:" CssClass="fijoLabel"/>
                </td>
                <td width="35%">
                    <asp:TextBox ID="txtTotalDiasRecon" runat="server" CssClass="textBoxIngresoDatos" Enabled="False"  />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="25%" >
                </td>
                <td width="25%">
                    <asp:Label Id="errorNumDias" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblTotalValorPagados" runat="server" Text="Valor: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalValorPagados" runat="server" CssClass="textBoxIngresoDatos" 
                    oninput="validarVacio(this, 'errorValor', 'El campo es obligatorio')" 
                    onblur="validarVacio(this, 'errorValor', 'El campo es obligatorio')"
                    />
                </td>
                <td class="primeraColumna">
                    <asp:Label ID="lblTotalValorPagado" runat="server" Text="Total valor pagado:" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtTotalValorPagado" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" DataFormatString="{0:n0}" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorValor" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>

            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblObservacion" runat="server" Text="Observación: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtObservaciones" runat="server" type="text" CssClass="textBoxIngresoDatos"
                        oninput="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                        onblur="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')"
                        />
                     </td>
                         <td class="primeraColumna">
                             <asp:Label ID="Label5" runat="server" Text="Observación:" CssClass="fijoLabel" />
                         </td>
                         <td>
                             <asp:TextBox ID="txtObservacion" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" DataFormatString="{0:n0}" />
                         </td>
            </tr>
            <br />
             <tr>
                 <td class="primeraColumna">
                     <asp:Label ID="Label1" runat="server" Text="Fecha cobro: *" CssClass="fijoLabel" />
                 </td>
                 <td><asp:TextBox ID="txtFechaCobros" runat="server" type="date" CssClass="textBoxIngresoDatos"
                         oninput="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                         onblur="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')"
                         />
                      </td>
                     <td class="primeraColumna">
                         <asp:Label ID="Label6" runat="server" Text="Fecha cobro:" CssClass="fijoLabel" />
                     </td>
                     <td>
                         <asp:TextBox ID="txtFechaCobro" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" DataFormatString="{0:n0}" />
                     </td>
         
             </tr>
            <br />
              <tr>
                 <td class="primeraColumna">
                     <asp:Label ID="Label2" runat="server" Text="Núm compr pago: *" CssClass="fijoLabel" />
                 </td>
                 <td>
                     <asp:TextBox ID="txtNumComprobantes" runat="server" type="text" CssClass="textBoxIngresoDatos"
                         oninput="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                         onblur="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')"
                         />
                      </td>
                     <td class="primeraColumna">
                         <asp:Label ID="Label7" runat="server" Text="Núm compr pago:" CssClass="fijoLabel" />
                     </td>
                     <td>
                         <asp:TextBox ID="txtNumComprobante" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" DataFormatString="{0:n0}" />
                     </td>
          
             </tr>
            <br />
            <tr>
                <td class="primeraColumna">
                    <asp:Label ID="lblPago" runat="server" Text="Fecha pago: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtFechaPagos" runat="server" type="date" CssClass="textBoxIngresoDatos"
                        oninput="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                        onblur="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')"
                        />
                     </td>
                     <td class="primeraColumna">
                         <asp:Label ID="lblPagoA" runat="server" Text="Fecha pago:" CssClass="fijoLabel" />
                     </td>
                     <td>
                         <asp:TextBox ID="txtFechaPago" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" DataFormatString="{0:n0}" />
                     </td>
                
            </tr>
            <br />
             <tr>
                <td class="primeraColumna">
                    <asp:Label ID="Label4" runat="server" Text="Num. Aut. Pago: *" CssClass="fijoLabel" />
                </td>
                <td>
                    <asp:TextBox ID="txtMumAutPags" runat="server" type="text" CssClass="textBoxIngresoDatos"
                        oninput="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')" 
                        onblur="validarNumeros(this, 'errorObservacion', 'El campo es obligatorio', 'El campo solo permite números')"
                        />
                     </td>
                 <td class="primeraColumna">
                     <asp:Label ID="Label9" runat="server" Text="Num. Aut. Pago:" CssClass="fijoLabel" />
                 </td>
                 <td>
                     <asp:TextBox ID="txtMumAutPag" runat="server" CssClass="textBoxIngresoDatos" Enabled="False" DataFormatString="{0:n0}" />
                 </td>
            
            </tr>
            <br />
            <tr>
                <td class="primeraColumna">
                </td>
                <td>
                    <asp:Label Id="errorObservacion" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
                </td>
            </tr>        
            
            <tr>
                <td colspan="2">
                    <asp:Button ID="btnAjustar" runat="server" Text="Ajustar" CssClass="miBoton btnRegistrar" />
                </td>
            </tr>

            <tr>
                <td>
                    <asp:HiddenField ID="hdfEmpleado" runat="server" Value="0" />
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgErrorDos" runat="server" ImageUrl="~/Imagenes/error.jpg" CssClass="errorImg" Visible="false"/>
                </td>
                <td>
                    <asp:Label ID="lblErrorDos" runat="server" CssClass="errorModificado" Visible="false"/>
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgAdvertenciaDos" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblAdvertenciaDos" runat="server" CssClass="advertenciaModificado" Visible="false" />
                </td>
            </tr>
            <tr>
                <td>
                    <asp:Image ID="imgExitoDos" runat="server" ImageUrl="~/Imagenes/exito.png" CssClass="errorImg" Visible="false" />
                </td>
                <td>
                    <asp:Label ID="lblExitoDos" runat="server" CssClass="exitoModificado" Visible="false" />
                </td>
            </tr>
            <tr>
                <td>&nbsp;</td>
            </tr>
        </table>

        <div class="fila-completa" id="titulo-caja-historial">

        </div>
        <asp:GridView ID="GridViewLogs" runat="server" AutoGenerateColumns="true" CssClass="table table-bordered"></asp:GridView>

        <asp:Panel ID="pnlHistorial" runat="server" Visible="false">
         <h2 class="titulo-form text-center">HISTORIAL DE AJUSTES DE PAGO</h2>
            </asp:Panel>

        <table class="datagridListado" width="100%">
            <tr>
                <td align="center">
                    <asp:GridView ID="grdConfi" runat="server" AutoGenerateColumns="False" CellPadding="6" CssClass="Grilla" 
                        DataKeyNames="IDPAGO" ForeColor="#333333" GridLines="None" ShowFooter="True" PageSize="5" Width="80%" 
                        AllowPaging="True" OnPageIndexChanging="grdConfi_PageIndexChanging">
                
                        <AlternatingRowStyle CssClass="alt" />
                
                        <Columns>
                            <asp:BoundField DataField="IDPAGO" HeaderText="ID Pago">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="NUMDIAREC" HeaderText="Número de días reconocidos">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="VALAPR" HeaderText="Valor aprobado">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="OBSERV" HeaderText="Observación">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="FECCOB" HeaderText="Fecha de Cobro">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="NUMCOMPAG" HeaderText="Comprobante Pago">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="FECPAG" HeaderText="Fecha de Pago">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="NUMAUTPAG" HeaderText="Autoriza Pago">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>

                            <asp:BoundField DataField="Fecha" HeaderText="Fecha de Modificación">
                                <HeaderStyle HorizontalAlign="Center" />
                                <ItemStyle HorizontalAlign="Center" />
                            </asp:BoundField>
                        </Columns>

                        <FooterStyle CssClass="footer" />
                        <PagerStyle CssClass="pgr" />
                        <RowStyle HorizontalAlign="Left" />
                    </asp:GridView>
                </td>
            </tr>

            <!-- Botón de Regresar -->
             <tr>
                <td colspan="2">
                    <asp:Button ID="btnRegresar" runat="server" Text="Regresar" CssClass="miBoton btnRegistrar" Visible="false" />
                </td>
            </tr>
        
            <!-- Mensajes de error, advertencia y éxito -->
            <tr>
                <td colspan="6" class="text-center">
                    <asp:Image ID="imgError" runat="server" ImageUrl="~/Imagenes/error.jpg" Height="25px" Visible="false" />
                    <asp:Label ID="lblError" runat="server" CssClass="alert alert-danger w-75" Visible="false"></asp:Label>
                </td>
            </tr>

            <tr>
                <td colspan="6" class="text-center">
                    <asp:Image ID="imgAdvertencia" runat="server" ImageUrl="~/Imagenes/advertencia.jpg" Height="20px" Visible="false" />
                    <asp:Label ID="lblAdvertencia" runat="server" CssClass="alert alert-warning w-75" Visible="false"></asp:Label>
                </td>
            </tr>

            <tr>
                <td colspan="6" class="text-center">
                    <asp:Image ID="imgExito" runat="server" ImageUrl="~/Imagenes/exito.png" Height="20px" Visible="false" />
                    <asp:Label ID="lblExito" runat="server" CssClass="alert alert-success w-75" Visible="false"></asp:Label>
                </td>
            </tr>
        </table>

            </div>

        </asp:Content>