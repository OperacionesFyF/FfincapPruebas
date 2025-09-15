Imports System
Imports System.Data.SqlClient
Imports System.Net
Imports System.Net.Mail
Imports System.Threading
Imports System.Threading.Tasks
Imports Azure.Identity
Imports ClosedXML.Excel
Imports Microsoft.Graph
Imports OfficeOpenXml.FormulaParsing.Excel.Functions

Public Class RecuperarPassword
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Private validacionLogin As New AlgortimoAES.AlgoritmoAES("T4rn1s")
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        If Not IsPostBack Then
            lblMensaje.Text = ""
        End If
    End Sub


    Protected Async Sub btnVerificar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnVerificar.Click

        Dim correoIngresado As String = txtCodigo.Text.Trim()
        If String.IsNullOrEmpty(correoIngresado) Then
            lblMensaje.Text = "Por favor ingrese su usuario/correo."
            Return
        End If

        Try
            sql = "SELECT * FROM " & database & "..usuarios WHERE email = '" & correoIngresado & "'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count <> 0 Then
                Dim nombre As String = ds.Tables(0).Rows(0).Item("nombre").ToString()
                Dim nuevaContrasena As String = GenerarContrasenaProvisional(8)
                Dim sqlUpdate As String = "UPDATE " & database & "..usuarios SET CLAVE = '" & nuevaContrasena & "' , CAMBIARCLAVE='1' WHERE EMAIL = '" & correoIngresado & "'"
                cls.Ejecutar(sqlUpdate)
                Await EnviarCorreoReporte(correoIngresado, nombre, nuevaContrasena)

                lblMensaje.ForeColor = System.Drawing.Color.Green
                lblMensaje.Text = "Se ha enviado una contraseña provisional a su correo."
                btnVolverLogin.Visible = True


            Else
                lblMensaje.ForeColor = System.Drawing.Color.Red
                lblMensaje.Text = "El usuario no existe."
            End If

        Catch ex As Exception
            lblMensaje.ForeColor = System.Drawing.Color.Red
            lblMensaje.Text = "Error al procesar la solicitud."
        End Try

    End Sub
    Protected Sub btnVolverLogin_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnVolverLogin.Click
        Response.Redirect("Login.aspx")
    End Sub

    Private Function GenerarContrasenaProvisional(tamano As Integer) As String
        Dim caracteres As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789"
        Dim resultado As New System.Text.StringBuilder()
        Dim rnd As New Random()

        For i As Integer = 1 To tamano
            Dim index As Integer = rnd.Next(0, caracteres.Length)
            resultado.Append(caracteres(index))
        Next

        Return resultado.ToString()
    End Function
    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)
        sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo"
        Dim ds As DataSet = cls.CrearDS(sql)
        Dim tenantId As String = ""
        Dim clientId As String = ""
        Dim clientSecret As String = ""
        Dim Correo As String = ""
        If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
            Dim row As DataRow = ds.Tables(0).Rows(0)

            tenantId = row("tenantId").ToString()
            clientId = row("clientId").ToString()
            clientSecret = row("clientSecret").ToString()

            Correo = row("Correo").ToString()
        Else
        End If
        Dim clientSecretCredential As New ClientSecretCredential(
        tenantId,
        clientId,
        clientSecret
    )
        Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
        Return graphClient
    End Function
    Private Async Function EnviarCorreoReporte(correoIngresado As String, nombre As String, nuevaContrasena As String) As Task
        Try
            Dim graphClient As GraphServiceClient = Await GetGraphClient()
            Dim correoDestino As String = correoIngresado
            If String.IsNullOrWhiteSpace(correoDestino) Then
                lblError.Text = "No se ha definido un correo de destino en la sesión."
                lblError.Visible = True
                Return
            End If

            Dim contenidoHtml As String = $"
<html>
<head>
    <style>
        @import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@400;600&display=swap');
        body {{
            margin: 0;
            padding: 0;
            background-color: #f0f4f8;
            font-family: 'Montserrat', sans-serif;
            color: #444;
        }}
        .email-container {{
            max-width: 500px;
            margin: 40px auto;
            background: #ffffff;
            border-radius: 12px;
            box-shadow: 0 8px 20px rgba(0,0,0,0.1);
            overflow: hidden;
            border: 1px solid #dbe6f1;
        }}
        .email-header {{
            background: linear-gradient(135deg, #4A90E2, #357ABD);
            padding: 30px 20px;
            text-align: center;
            color: #fff;
        }}
        .email-header h1 {{
            margin: 0;
            font-weight: 600;
            font-size: 26px;
            letter-spacing: 1.2px;
        }}
        .email-body {{
            padding: 30px 25px;
            font-size: 16px;
            line-height: 1.5;
            color: #555;
        }}
        .email-body p {{
            margin-bottom: 20px;
        }}
        .password-box {{
            display: block;
            margin: 20px auto;
            background: #E6F0FB;
            border: 2px dashed #4A90E2;
            color: #1E5BAA;
            font-size: 22px;
            font-weight: 700;
            padding: 15px 25px;
            border-radius: 8px;
            text-align: center;
            width: fit-content;
            user-select: all;
            letter-spacing: 2px;
        }}
        .email-footer {{
            background-color: #f7fafe;
            padding: 20px;
            font-size: 14px;
            color: #7a8da1;
            text-align: center;
            border-top: 1px solid #dbe6f1;
        }}
        .email-footer p {{
            margin: 5px 0;
        }}
        .highlight {{
            color: #357ABD;
            font-weight: 600;
        }}
        a.support-link {{
            color: #4A90E2;
            text-decoration: none;
            font-weight: 600;
        }}
        a.support-link:hover {{
            text-decoration: underline;
        }}
    </style>
</head>
<body>
    <div class='email-container'>
        <div class='email-header'>
            <h1>Restablecimiento de Contraseña</h1>
        </div>
        <div class='email-body'>
            <p>¡Hola <span class='highlight'>{nombre}</span>!</p>
            <p>Hemos recibido una solicitud para restablecer tu contraseña.</p>
            <p>Tu contraseña provisional es:</p>
            <span class='password-box'>{nuevaContrasena}</span>
            <p>Utiliza esta contraseña para iniciar sesión. Te recomendamos cambiarla inmediatamente por una nueva y segura.</p>
            <p>Si no solicitaste este cambio, ignora este correo o <a href='mailto:auxiliar1@foreroconsultores.com' class='support-link'>contacta con soporte</a>.</p>
            <p>Gracias por confiar en nosotros.</p>
        </div>
        <div class='email-footer'>
            <p>Saludos cordiales,</p>
            <p>El equipo de soporte de <strong>Forero Consultores</strong></p>
            <p>&copy; 2025 Forero Consultores. Todos los derechos reservados.</p>
        </div>
    </div>
</body>
</html>"

            Dim mensaje As New Microsoft.Graph.Models.Message With {
            .Subject = $"Servicio de Alertas y Notificaciones F & F Consultores",
            .Body = New Microsoft.Graph.Models.ItemBody With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content = contenidoHtml
            },
            .ToRecipients = New List(Of Microsoft.Graph.Models.Recipient) From {
                New Microsoft.Graph.Models.Recipient With {
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {
                        .Address = correoDestino
                    }
                }
            }
        }

            Dim remitente As String = ""
            sql = "SELECT TOP 1 Correo FROM " & database & "..ConfiguracionCorreo"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                remitente = ds.Tables(0).Rows(0)("Correo").ToString()
            End If

            Await graphClient.Users(remitente).SendMail.PostAsync(
            New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
                .Message = mensaje,
                .SaveToSentItems = True
            }
        )

        Catch ex As Exception
            lblError.Text = "Error al enviar el correo: " & ex.ToString()
            lblError.Visible = True
            Dim zonaHorariaColombia As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
            Dim fechaActual As String = TimeZoneInfo.ConvertTime(DateTime.Now, zonaHorariaColombia).ToString("yyyy-MM-dd HH:mm:ss")
            Dim mensajeError As String = "Error enviando el correo de recuperacion: " & ex.Message
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Desconocido")
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                               "VALUES ('" & mensajeError.Replace("'", "''") & "', '" & fechaActual &
                               "', 'ERROR', '" & usuario.Replace("'", "''") & "', 'Error correo recuperacion', '540')"
            cls.Ejecutar(logSql)
        End Try
    End Function

End Class
