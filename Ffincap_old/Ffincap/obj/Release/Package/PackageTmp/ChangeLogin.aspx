<%@ Page Language="VB" AutoEventWireup="false" CodeBehind="ChangeLogin.aspx.vb" Inherits="Ffincap.ChangeLogin" Async="true" %>
<!DOCTYPE html>
<html>
<head runat="server">
    <title>Cambiar Contraseña</title>
    <style>
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            background:  #f8f8ff;
            color: #333;
            display: flex;
            justify-content: center;
            align-items: center;
            height: 100vh;
            margin: 0;
        }

        .login {
            background: #fff;
            padding: 30px 40px;
            border-radius: 12px;
            box-shadow: 0 10px 25px rgba(0, 0, 0, 0.1);
            width: 100%;
            max-width: 400px;
            text-align: center;
        }

        .login h1 {
            font-size: 24px;
            margin-bottom: 20px;
            color: #222;
        }

        .login p {
            margin-bottom: 15px;
        }

        .login input[type=text],
        .login input[type=password] {
            width: 100%;
            padding: 12px 15px;
            border: 1px solid #ccc;
            border-radius: 8px;
            font-size: 16px;
            transition: border-color 0.3s;
        }

        .login input[type=text]:focus,
        .login input[type=password]:focus {
            border-color: #667eea;
            outline: none;
        }

        .login p.submit {
            margin-top: 20px;
        }

        .login input[type=submit],
        .login .aspnet-button {
            background-color: #667eea;
            color: #fff;
            border: none;
            padding: 12px 20px;
            border-radius: 8px;
            font-size: 16px;
            cursor: pointer;
            transition: background-color 0.3s;
        }

        .login input[type=submit]:hover,
        .login .aspnet-button:hover {
            background-color: #5567d1;
        }

        #password-conditions p {
            font-size: 14px;
            text-align: left;
            margin: 5px 0;
            color: red;
        }

        #password-conditions p.valid {
            color: green;
        }
         .login .logo {
     width: 80px;
     margin-bottom: 20px;
     transition: transform 0.3s ease;
 }

 .login .logo:hover {
     transform: scale(1.05);
 }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <div class="login">
             <asp:Image ID="Image1" runat="server" ImageUrl="~/Imagenes/emp/emp_fyf-removebg-preview.png" CssClass="logo" />
            <h1>Cambiar Contraseña</h1>

            <p>
                <asp:TextBox ID="txtPassword" runat="server" placeholder="Nueva Contraseña" TextMode="Password" />
            </p>

            <p>
                <asp:TextBox ID="txtPasswordConfirmacion" runat="server" placeholder="Confirmar Nueva Contraseña" TextMode="Password" />
            </p>

            <div id="password-conditions">
                <p id="length">❌ Al menos 12 caracteres</p>
                <p id="uppercase">❌ Al menos una letra mayúscula</p>
                <p id="lowercase">❌ Al menos una letra minúscula</p>
                <p id="number">❌ Al menos un número</p>
                <p id="special">❌ Al menos un carácter especial</p>
            </div>

            <p class="remember_me">
                <asp:Label ID="lblMensaje" runat="server" />
            </p>

            <p class="submit">
                <asp:Button ID="btnLogin" runat="server" Text="Cambiar contraseña" CssClass="aspnet-button" />
            </p>
        </div>
    </form>

    <script>
        document.addEventListener("DOMContentLoaded", function () {
            var passwordInput = document.getElementById('<%= txtPassword.ClientID %>');

            passwordInput.addEventListener('input', function () {
                var password = passwordInput.value;

                var lengthCondition = password.length >= 12;
                var uppercaseCondition = /[A-Z]/.test(password);
                var lowercaseCondition = /[a-z]/.test(password);
                var numberCondition = /\d/.test(password);
                var specialCondition = /[\W_]/.test(password);

                updateCondition('length', lengthCondition);
                updateCondition('uppercase', uppercaseCondition);
                updateCondition('lowercase', lowercaseCondition);
                updateCondition('number', numberCondition);
                updateCondition('special', specialCondition);
            });

            function updateCondition(id, isValid) {
                var element = document.getElementById(id);
                if (isValid) {
                    element.classList.add('valid');
                    element.innerHTML = '✅ ' + element.innerHTML.substring(2);
                } else {
                    element.classList.remove('valid');
                    element.innerHTML = '❌ ' + element.innerHTML.substring(2);
                }
            }
        });
    </script>
</body>
</html>
