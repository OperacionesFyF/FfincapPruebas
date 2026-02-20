<%@ Page Language="vb" AutoEventWireup="false" MasterPageFile="~/Maestra.Master" CodeBehind="ProcesoDrive.aspx.vb" Inherits="Ffincap.ProcesoDrive" %>

<asp:Content ID="Content1" ContentPlaceHolderID="head" runat="server">
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/estilos.css"/>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formsDos.css"/>
<style type="text/css">
 .Grilla {
     width: 75%;
     table-layout: fixed;
     border-collapse: collapse;
     white-space: nowrap;
 }
    .Grilla td, .Grilla th {
        padding: 2px 1px;   
        font-size: 12px;
    }
    .editable {
        min-width: 100px;
        padding: 4px;
        border: 1px dashed #ccc;
        background-color: #f9f9f9;
        cursor: text;
        font-size: 12px;
        box-sizing: border-box;
    }
    .editable:focus {
        outline: 2px solid #0078d4;
        background-color: #fff;
        border-color: #00cc66;
        box-shadow: 0 0 5px rgba(0,204,102,0.3);
    }
    .botones-contenedor {
        display: flex;
        justify-content: center;
        gap: 20px;
        flex-wrap: wrap;
        padding: 20px 0;
    }
    .btn-accion {
        background-color: #007bff; 
        border: none;
        color: white;
        padding: 12px 20px;
        font-size: 14px;
        border-radius: 8px;
        cursor: pointer;
        transition: background-color 0.3s ease;
        min-width: 180px;
        text-align:center;
        display: block;
    margin: 0 auto;
    }
    .btn-accion:hover {
        background-color: #0056b3;
    }   
    /* MODAL STYLES - ESPECÍFICO PARA ESTE FORMULARIO */
    #modalEditar {
        display: none !important;
        position: fixed;
        z-index: 99999;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background: rgba(0,0,0,0.6);
        justify-content: center;
        align-items: center;
        padding: 20px;
        overflow-y: auto;
    }
    #modalEditar.show {
        display: flex !important;
    }
    #resultadoModal {
        display: none !important;
        position: fixed;
        z-index: 99999;
        top: 0;
        left: 0;
        width: 100%;
        height: 100%;
        background: rgba(0,0,0,0.6);
        justify-content: center;
        align-items: center;
        padding: 20px;
        overflow-y: auto;
    }
    #resultadoModal.show {
        display: flex !important;
    }
    .modal-content {
        background: #ffffff;
        padding: 30px 40px;
        border-radius: 16px;
        width: 50%;
        max-width:900px;
        max-height: 90vh;
        overflow-y: auto;
        box-shadow: 0 12px 30px rgba(0,0,0,0.25);
        animation: fadeIn 0.35s ease;
        position: relative;
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        z-index: 100000;
    }
    .close {
        position: absolute;
        top: 15px;
        right: 20px;
        font-size: 28px;
        font-weight: bold;
        color: #555;
        cursor: pointer;
        transition: color 0.2s;
        z-index: 100001;
    }
    .close:hover {
        color: #00cc66;
    }
    @keyframes fadeIn {
        from {
            opacity: 0;
            transform: scale(0.95);
        }
        to {
            opacity: 1;
            transform: scale(1);
        }
    }
    .modal-content h3 {
        margin-top: 0;
        margin-bottom: 25px;
        font-size: 22px;
        color: #00467f;
        text-align: center;
    }
    .modal-table {
        width: 100%;
        border-collapse: collapse;
    }
    .modal-table tr {
        display: grid;
        grid-template-columns: 1fr 1fr 1fr 1fr;
        gap: 15px;
        margin-bottom: 12px;
    }
    .modal-table td {
        display: flex;
        flex-direction: column;
        padding: 0;
    }
    .modal-table label {
        font-weight: 600;
        color: #333;
        font-size: 11px;
        margin-bottom: 4px;
    }
    .modal-table .editable {
        width: 100%;
        padding: 7px 10px;
        border: 1px solid #ccc;
        border-radius: 6px;
        font-size: 12px;
        box-sizing: border-box;
    }
    .modal-table .editable:focus {
        outline: 2px solid #0078d4;
        border-color: #0078d4;
        background-color: #fff;
    }
    .modal .btn-accion {
        display: block;
        margin: 20px auto 0;
        width: 200px;
    }
    /* Responsive */
    @media (max-width: 1200px) {
        .modal-table tr {
            grid-template-columns: 1fr 1fr 1fr;
        }
    }
    @media (max-width: 900px) {
        .modal-table tr {
            grid-template-columns: 1fr 1fr;
        }
    }
    @media (max-width: 768px) {
        .modal-content {
            padding: 20px;
            max-width: 95%;
        }
        .modal-table tr {
            grid-template-columns: 1fr;
        }
    }
</style>
</asp:Content>
<asp:Content ID="Content3" ContentPlaceHolderID="ContentPlaceHolder2" runat="server">
    <div class="SegundaCajaOpaca" style="width: 750px; margin: 0 auto;">
        <div class="fila-completa" id="titulo-caja">
            <h2 class="titulo-form">&nbsp;GESTIONAR LAS INCAPACIDADES DEL FORMULARIO</h2>
        </div>
       <table id="tblExcepcion" runat="server" width="100%">
            <tr>
                <td class="primeraColumna" width="20%">
                    <asp:Label ID="lblFecDesde" runat="server" Text="Fecha desde: *" CssClass="SeguFijoLabel" />
                </td>
                <td width="30%">
                    <asp:TextBox ID="txtFecDesde" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="95%" />
                </td>
                <td class="primeraColumna" width="15%">
                    <asp:Label ID="lblFecHasta" runat="server" Text="Fecha hasta: *" CssClass="SeguFijoLabel" />
                </td>
                <td width="30%">
                    <asp:TextBox ID="txtFecHasta" runat="server" type="date" CssClass="textBoxDatosIngreso" Width="95%" />
                </td>
                <td class="primeraColumna" width="15%" style="text-align: center; vertical-align: middle;">
                    <asp:Button ID="btnDescargarBD" runat="server" Text="Buscar" CssClass="miBoton btnRegistrar" />
                </td>
            </tr>
            <tr>
                <td class="primeraColumna" width="40%"></td>
                <td width="15%">
                    <asp:Label Id="errorFecInicia" runat="server" CssClass="mensajeError" ClientIDMode="Static"/>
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