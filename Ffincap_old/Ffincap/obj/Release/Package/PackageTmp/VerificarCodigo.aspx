<%@ Page Language="VB"  Async="true" AutoEventWireup="true" CodeBehind="VerificarCodigo.aspx.vb" Inherits="Ffincap.VerificarCodigo" %>

<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8">
    <meta name="viewport" content="width=device-width, initial-scale=1">
    <meta http-equiv="X-UA-Compatible" content="IE=edge,chrome=1">
    <title>Verificación Doble Factor</title>
    <style>
        body {
            font-family: 'Poppins', sans-serif;
            display: flex;
            justify-content: center;
            align-items: center;
            height: 100vh;
            margin: 0;
            background-image:url('Imagenes/14473.jpg') ;

        }
        .btn-secondary {
    width: 60%;
    padding: 10px;
    background-color: white;
    border: 2px solid #667eea;
    color: #667eea;
    font-size: 14px;
    font-weight: 500;
    border-radius: 5px;
    cursor: pointer;
    margin-top: 10px;
    transition: background-color 0.3s, color 0.3s;
}

.btn-secondary:hover {
    background-color: #667eea;
    color: white;
}

        .container {
            background: white;
            padding: 30px;
            border-radius: 10px;
            box-shadow: 0 4px 10px rgba(0, 0, 0, 0.1);
            text-align: center;
            width: 100%;
            max-width: 400px;
        }

        .container h1 {
            font-size: 22px;
            margin-bottom: 15px;
            color: #333;
        }

        .container p {
            font-size: 14px;
            color: #666;
        }

        .input-box {
            width: 100%;
            padding: 10px;
            margin-top: 10px;
            border: 1px solid #ccc;
            border-radius: 5px;
            font-size: 16px;
        }

        .btn {
            width: 100%;
            padding: 10px;
            background: #667eea;
            border: none;
            color: white;
            font-size: 16px;
            border-radius: 5px;
            cursor: pointer;
            margin-top: 10px;
        }

        .btn:hover {
            background: #5a67d8;
        }

        .error-message {
            color: red;
            margin-top: 10px;
        }

        .logo {
            width: 100px;
            margin-bottom: 15px;
        }
    </style>
</head>
<body>
    <div>
    <form id="form1" runat="server">
        <div class="container">
            <asp:Image ID="Image1" runat="server" ImageUrl="~/Imagenes/emp/emp_fyf-removebg-preview.png" CssClass="logo" />
            <h1>Verificación de Doble Autenticación</h1>
            <p>Ingrese el código de verificación que recibió en su correo :</p>
            <asp:TextBox ID="txtCodigo" runat="server" CssClass="input-box"></asp:TextBox>
            <asp:Button ID="btnVerificar" runat="server" Text="Verificar" CssClass="btn" OnClick="btnVerificar_Click" />
            <asp:Label ID="lblMensaje" runat="server" CssClass="error-message"></asp:Label>
            <asp:Button ID="btnReenvio" runat="server" Text="Nuevo Código" CssClass="btn-secondary" OnClick="btnReenvio_Click" />
        </div>
    </form>
    </div>
</body>
</html>
