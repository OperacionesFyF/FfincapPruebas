Imports System
Imports System.Data.SqlClient
Imports System.Net
Imports System.Net.Mail
Imports System.Threading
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


    Protected Sub btnVerificar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnVerificar.Click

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
                EnviarCorreo(correoIngresado, nombre, nuevaContrasena)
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

    Private Function ObtenerConfiguracionCorreo() As (String, String, String, Integer)
        Dim correo As String = ""
        Dim clave As String = ""
        Dim host As String = ""
        Dim puerto As Integer = 587
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Using con As New SqlConnection(connectionString)
            Dim query As String = "SELECT TOP 1 Correo, Clave, Host, Puerto FROM ConfiguracionCorreo"
            Using cmd As New SqlCommand(query, con)
                con.Open()
                Using reader = cmd.ExecuteReader()
                    If reader.Read() Then
                        correo = reader("Correo").ToString()
                        clave = reader("Clave").ToString()
                        host = reader("Host").ToString()
                        If Not IsDBNull(reader("Puerto")) Then
                            puerto = Convert.ToInt32(reader("Puerto"))
                        End If
                    End If
                End Using
            End Using
        End Using
        Return (correo, clave, host, puerto)
    End Function
    Private Sub EnviarCorreo(ByVal correoDestino As String, ByVal nombre As String, ByRef nuevaContrasena As String)
        Try
            Dim configuracion = ObtenerConfiguracionCorreo()
            Dim correoOrigen As String = configuracion.Item1
            Dim clave As String = configuracion.Item2
            Dim host As String = configuracion.Item3
            Dim puerto As Integer = configuracion.Item4
            Dim smtp As New SmtpClient(host)
            smtp.Port = puerto
            smtp.Credentials = New NetworkCredential(correoOrigen, clave)
            smtp.EnableSsl = True
            Dim mensaje As New MailMessage()
            mensaje.From = New MailAddress(correoOrigen, "F Y F Consultores - Notificaciones")
            mensaje.To.Add(correoDestino)
            mensaje.IsBodyHtml = True
            mensaje.Subject = "Servicio de Alertas y Notificaciones  F & F Consultores"
            mensaje.Body = $"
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


            smtp.Send(mensaje)
        Catch ex As Exception
            Me.lblMensaje.Text = "Error enviando el correo: " & ex.Message
            Dim zonaHorariaColombia As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
            Dim fechaActual As String = TimeZoneInfo.ConvertTime(DateTime.Now, zonaHorariaColombia).ToString("yyyy-MM-dd HH:mm:ss")
            Dim mensajeError As String = "Error enviando el correo: " & ex.Message
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Desconocido")
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                               "VALUES ('" & mensajeError.Replace("'", "''") & "', '" & fechaActual &
                               "', 'ERROR', '" & usuario.Replace("'", "''") & "', 'Error', '540')"
            cls.Ejecutar(logSql)
        End Try
    End Sub
End Class
