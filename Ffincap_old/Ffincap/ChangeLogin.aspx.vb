Imports System.Data.SqlClient
Imports System.Net
Imports System.Net.Mail
Public Class ChangeLogin
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Private validacionLogin As New AlgortimoAES.AlgoritmoAES("T4rn1s")
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnLogin_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLogin.Click
        Try
            Dim password As String = txtPassword.Text
            Dim passwordConfirm As String = txtPasswordConfirmacion.Text
            Dim regex As New Regex("^(?=.*[A-Z])(?=.*[a-z])(?=.*\d)(?=.*[\W_]).{12,}$")
            If password <> passwordConfirm Then
                lblMensaje.Text = "Las contraseñas no coinciden."
                lblMensaje.ForeColor = System.Drawing.Color.Red
                Exit Sub
            End If
            If Not regex.IsMatch(password) Then
                lblMensaje.Text = "La contraseña debe tener al menos 12 caracteres, incluir una mayúscula, una minúscula, un número y un carácter especial."
                lblMensaje.ForeColor = System.Drawing.Color.Red
                Exit Sub
            End If
            Dim idUsuario As String = If(Session("idUsuario") IsNot Nothing, Session("idUsuario").ToString(), "")
            Dim nombreUsuario As String = If(Session("nombre") IsNot Nothing, Session("nombre").ToString(), "")
            If String.IsNullOrEmpty(idUsuario) Then
                Me.lblMensaje.Text = "Error: No se encontró el usuario en la sesión."
                Exit Sub
            End If
            Dim newPassword As String = ""
            Dim vl_sError As String = ""
            Dim vl_sMensaje As String = ""
            validacionLogin.encriptarCadena(password, newPassword, vl_sError, vl_sMensaje)
            If vl_sError <> "0" Then
                Me.lblMensaje.Text = vl_sMensaje
                Exit Sub
            End If
            If String.IsNullOrEmpty(newPassword) Then
                Me.lblMensaje.Text = "Error: La nueva contraseña no es válida."
                Exit Sub
            End If
            Dim connString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
            If String.IsNullOrEmpty(connString) Then
                Me.lblMensaje.Text = "Error: La cadena de conexión no está configurada correctamente."
                Exit Sub
            End If
            Dim sql As String = "UPDATE usuarios " &
                            "SET clave=@clave, cambiarclave=0, UltimoCambioPassword=GETDATE() " &
                            "WHERE email=@email"
            Using conn As New SqlConnection(connString)
                conn.Open()
                Using cmd As New SqlCommand(sql, conn)
                    cmd.Parameters.AddWithValue("@clave", newPassword)
                    cmd.Parameters.AddWithValue("@email", idUsuario)
                    cmd.ExecuteNonQuery()
                End Using
            End Using
            System.Diagnostics.Debug.WriteLine("Su contraseña se ha cambiado con éxito.")
            EnviarCorreo(idUsuario, nombreUsuario)
            Session("MostrarMenu") = "1"
            Response.Redirect("~/Login.aspx", False)
        Catch ex As Exception
            Me.lblMensaje.Text = "Error: " & ex.Message
        End Try
    End Sub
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
    Private Sub EnviarCorreo(ByVal correoDestino As String, ByVal nombre As String)
        Try
            Dim configuracion = ObtenerConfiguracionCorreo()
            Dim correoOrigen As String = configuracion.Item1
            Dim clave As String = configuracion.Item2
            Dim host As String = configuracion.Item3
            Dim puerto As Integer = configuracion.Item4
            Dim zonaColombia As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
            Dim fechaColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.UtcNow, zonaColombia)
            Dim fechaExperi As Date = fechaColombia.AddDays(45)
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
                        body {{
                            font-family:'Google Sans', Roboto, RobotoDraft, Helvetica, Arial, sans-serif;;

                            line-height: 1.6;
                            color: #333;
                            margin: 0;
                            padding: 0;
                            background-color: #f8f1f1;
                        }}

                        .container {{
                            max-width: 500px;
                            max-height :500px;
                            margin: 20px auto;
                            padding: 20px;
                            background-color: white;
                            border: 1px solid #ddd;
                            box-shadow: 0 2px 5px rgba(0, 0, 0, 0.1);
                        }}

                        .header {{
                            background-image: radial-gradient(circle at 38.76% 30.53%, #68b6c0 0, #65a3ad 25%, #628f99 50%, #5e7c84 75%, #596a70 100%);
                            color: white;
                            padding: 70px;
                            text-align: center;
            
                        }}

                        .content {{
                            padding: 20px;
                            font-size: 16px;
                        }}

                        .footer {{
                            background-color: #eee;
                            padding: 10px;
                            text-align: center;
                            font-size: 0.9em;
                            border-radius: 0 0 5px 5px;
                            color: #666;
                        }}

                        p {{
                            margin-bottom: 15px;
                        }}

                        strong {{
                            color: black;
                            font-size: 18px;
                        }}
                        .fondo{{
                
                            background-color:#f0f0f0;
                            max-width: 100%;
                            padding: 20px;
                            }}
                    </style>
                </head>
                <body>
                <div class='fondo'>
                    <div class='container'>
                        <div class='header'></div>
                        <div class='content'>
                            <p>¡Hola! {nombre}</p>
                            <p>Queremos informarte que tu contraseña ha sido cambiada exitosamente. Aquí tienes los detalles de la actualización:</p>
                            <ul>
                            <li>Fecha del cambio: {fechaColombia}</li>
                            <li>Correo electrónico: {correoDestino}</li>
                            <li>Su contraseña expirara :{fechaExperi}
                            </ul>
                            <p>Cordialmente,</p>
                        </div>
                        <div class='footer'>
                            <p>&copy; 2025 Forero Consultores</p>
                        </div>
                    </div>
                </div>
                </body>
                </html>"
            smtp.Send(mensaje)

        Catch ex As Exception
            Me.lblMensaje.Text = "Error enviando el correo: " & ex.Message
        End Try
    End Sub
#End Region
End Class
