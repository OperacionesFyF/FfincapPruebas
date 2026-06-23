<%@ Page Language="vb"  Async="true" AutoEventWireup="false" CodeBehind="Login.aspx.vb" Inherits="Ffincap.Login" %>

<!DOCTYPE html>
<html lang="es">
<head runat="server">
    <meta charset="utf-8" />
    <title>Ingreso Forero Consultores</title>
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <style>
        body {
            margin: 0;
            padding: 0;
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background: linear-gradient(135deg, #fcfeff, #ffffff);
            display: flex;
            justify-content: center;
            align-items: center;
            height: 100vh;
        }

        .login-container {
            background: white;
            border-radius: 12px;
            box-shadow: 0 10px 30px rgba(0,0,0,0.1);
            padding: 40px 30px;
            width: 100%;
            max-width: 380px;
            box-sizing: border-box;
            text-align: center;
        }

        .login-container h1 {
            font-size: 20px;
            margin-bottom: 30px;
            color: #1e293b;
        }

        .login-container input[type="text"],
        .login-container input[type="password"] {
            width: 100%;
            padding: 12px;
            margin-bottom: 15px;
            border: 1px solid #cbd5e1;
            border-radius: 8px;
            font-size: 14px;
            box-sizing: border-box;
        }

        .login-container input[type="text"]:focus,
        .login-container input[type="password"]:focus {
            border-color: #3b82f6;
            outline: none;
            box-shadow: 0 0 0 2px rgba(59,130,246,0.3);
        }

        .login-container input[type="submit"],
        .login-container button {
            background-color: #3b82f6;
            color: white;
            border: none;
            border-radius: 8px;
            padding: 12px;
            width: 100%;
            font-weight: bold;
            font-size: 14px;
            cursor: pointer;
            transition: background-color 0.2s ease-in-out;
        }

        .login-container input[type="submit"]:hover,
        .login-container button:hover {
            background-color: #2563eb;
        }

        .logo {
            max-width: 160px;
            margin-bottom: 20px;
        }

        .mensaje {
            color: #dc2626;
            font-size: 13px;
            margin-bottom: 10px;
        }
    </style>
</head>
<body>
    <form id="Form1" runat="server">
        <div class="login-container">
            <asp:Image ID="Image1" runat="server" CssClass="logo" ImageUrl="~/Imagenes/emp/emp_fyf-removebg-preview.png" />
            <h1>Iniciar sesión en Forero Consultores</h1>
            <asp:TextBox ID="txtUsuario" runat="server" placeholder="Usuario" CssClass="form-control" />
            <asp:TextBox ID="txtPassword" runat="server" placeholder="Contraseña" TextMode="Password" CssClass="form-control" />
            <asp:Label ID="lblMensaje" runat="server" CssClass="mensaje" />
            <asp:HyperLink ID="HyperLink1" runat="server" NavigateUrl="~/RecuperarPassword.aspx" Text="¿Olvidó su contraseña?" />
            <asp:Button ID="btnLogin" runat="server" Text="Ingresar" CssClass="btn btn-primary" />
        </div>
         <asp:Label ID="lblSuccess" runat="server" CssClass="success" Visible="false" />
 <asp:Label ID="lblError" runat="server" CssClass="error" Visible="false" />
    </form>
</body>
</html>
