<%@ Page Language="VB"  Async="true" AutoEventWireup="true" CodeBehind="RecuperarPassword.aspx.vb" Inherits="Ffincap.RecuperarPassword" %>

<!DOCTYPE html>
<html lang="es">
<head>
    <meta charset="utf-8" />
    <meta name="viewport" content="width=device-width, initial-scale=1" />
    <title>Restablecer Contraseña</title>
    <link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700&display=swap" rel="stylesheet" />
    <style>
        :root {
            --primary-color: #4a6ee0;
            --primary-color-hover: #3f5fd6;
            --background-color: #f9fafc;
            --card-background: #ffffff;
            --text-color: #222222;
            --text-muted: #666666;
            --error-color: #e53935;
            --border-radius: 12px;
        }

        * {
            box-sizing: border-box;
            margin: 0;
            padding: 0;
        }

        body {
            font-family: 'Inter', sans-serif;
            display: flex;
            justify-content: center;
            align-items: center;
            height: 100vh;
            background-color: var(--background-color);
            color: var(--text-color);
            padding: 20px;
        }

        .card {
            background-color: var(--card-background);
            border-radius: var(--border-radius);
            padding: 50px 40px;
            box-shadow: 0 8px 24px rgba(0, 0, 0, 0.08);
            max-width: 450px;
            width: 100%;
            text-align: center;
            transition: all 0.3s ease;
            animation: fadeIn 0.8s ease-in-out;
        }

        .card:hover {
            box-shadow: 0 12px 36px rgba(0, 0, 0, 0.12);
        }

        .card .logo {
            width: 80px;
            margin-bottom: 20px;
            transition: transform 0.3s ease;
        }

        .card .logo:hover {
            transform: scale(1.05);
        }

        .card h1 {
            font-size: 26px;
            font-weight: 700;
            margin-bottom: 10px;
            color: var(--text-color);
        }

        .card p {
            font-size: 15px;
            color: var(--text-muted);
            margin-bottom: 25px;
        }

        .input-box {
            width: 100%;
            padding: 14px 16px;
            margin-bottom: 20px;
            border: 1px solid #dcdcdc;
            border-radius: var(--border-radius);
            font-size: 16px;
            transition: border-color 0.3s ease, box-shadow 0.3s ease;
        }

        .input-box::placeholder {
            color: #aaa;
        }

        .input-box:focus {
            border-color: var(--primary-color);
            outline: none;
            box-shadow: 0 0 6px rgba(74, 110, 224, 0.3);
        }

        .btn {
            width: 100%;
            padding: 14px;
            border: none;
            border-radius: var(--border-radius);
            background-color: var(--primary-color);
            color: #ffffff;
            font-size: 16px;
            font-weight: 600;
            cursor: pointer;
            transition: background-color 0.3s ease, transform 0.2s ease;
        }

        .btn:hover {
            background-color: var(--primary-color-hover);
            transform: translateY(-1px);
        }

        .error-message {
            color: var(--error-color);
            margin-top: 16px;
            font-size: 14px;
        }

        @keyframes fadeIn {
            from {
                opacity: 0;
                transform: translateY(20px);
            }
            to {
                opacity: 1;
                transform: translateY(0);
            }
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <div class="card">
            <asp:Image ID="Image1" runat="server" ImageUrl="~/Imagenes/emp/emp_fyf-removebg-preview.png" CssClass="logo" />
            <h1>Restablecer Contraseña</h1>
            <p>Ingrese su usuario para continuar</p>
            <asp:TextBox ID="txtCodigo" runat="server" CssClass="input-box" placeholder="Usuario"></asp:TextBox>
            <asp:Button ID="btnVerificar" runat="server" Text="Verificar" CssClass="btn" OnClick="btnVerificar_Click" />
            <asp:Label ID="lblMensaje" runat="server" CssClass="error-message"></asp:Label>
            <asp:Button ID="btnVolverLogin" runat="server" Text="Iniciar sesion" CssClass="btn" OnClick="btnVolverLogin_Click" Visible="false" />
        </div>
                 <asp:Label ID="lblSuccess" runat="server" CssClass="success" Visible="false" />
 <asp:Label ID="lblError" runat="server" CssClass="error" Visible="false" />
    </form>
</body>
</html>
