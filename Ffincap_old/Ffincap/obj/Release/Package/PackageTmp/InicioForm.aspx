<%@ Page Language="vb" AutoEventWireup="false" CodeBehind="InicioForm.aspx.vb" Inherits="Ffincap.InicioForm" %>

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
        .btnIzqPantallaInicio {
            display: inline-block;
            padding: 35px 35px;
            background-color: #fff;
            color: #007bff;
            border: none;
            border-radius: 5px;
            align-items: center;
            font-size: 16px; 
        }
        .btnDerPantallaInicio {
            width: 100%; 
            max-width: 300px;
            padding: 25px 35px;
            white-space: normal; 
            word-wrap: break-word;
            background-color: #fff; 
            color: #007bff;
            border: none; 
            border-radius: 5px;
            font-size: 16px;
        }

    </style>
    <link rel="stylesheet" type="text/css" href="App_Themes/Tema1/formExterno.css"/>
    
</head>
<body>
    <form id="form1" runat="server" class="container" >

        <div class="header">
            <asp:Image ID="Image1" CssClass="imgLogo" runat="server" ImageUrl="~/Imagenes/emp/emp_sanignacio.png" />
        </div>
        <h3 class="text-center">Radicación de su incapacidad</h3>
        <div class="form-group">
            <div class="mitadFila" style="text-align: center;" >
                <asp:Panel ID="pnlRadNueva" Runat="server" Width="98%" >
                    <asp:Button ID="btnRadNueva" runat="server" Text="Registrar una nueva incapacidad" CssClass="btnIzqPantallaInicio" />
                </asp:Panel>
            </div>
            <div class="mitadFila" style="text-align: center;" >
                <asp:Panel ID="pnlRadComple" Runat="server" Width="98%" >
                    <asp:Button ID="btnRadComple" runat="server" Text="Agregar documentos a una incapacidad ya registrada" CssClass="btnDerPantallaInicio" />
                </asp:Panel>
            </div>
        </div>

    </form>
</body>
</html>
