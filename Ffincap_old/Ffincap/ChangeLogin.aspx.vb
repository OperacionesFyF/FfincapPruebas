Imports System.Data.SqlClient
Imports System.Net
Imports System.Net.Mail
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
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
    Protected Async Sub btnLogin_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnLogin.Click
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
            Dim vlsError As String = ""
            Dim vlsMensaje As String = ""
            validacionLogin.encriptarCadena(password, newPassword, vlsError, vlsMensaje)
            If vlsError <> "0" Then
                Me.lblMensaje.Text = vlsMensaje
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

            Dim errorCorreo As String = Await EnviarCorreo(idUsuario, nombreUsuario)
            Dim nombre As String = Session("usuario")
            Dim sqlNIT As String = "SELECT EMPRESA,NIT FROM " & database & "..empresas WHERE CODEMP = '" & Session("Empresa") & "'"
            Dim dsNIT As DataSet = cls.CrearDS(sqlNIT)
            Dim NombreEmpresa As String = ""
            Dim Nit As String = ""
            Dim Email As String = Session("Email")
            If dsNIT IsNot Nothing AndAlso dsNIT.Tables.Count > 0 AndAlso dsNIT.Tables(0).Rows.Count > 0 Then
                NombreEmpresa = dsNIT.Tables(0).Rows(0)("EMPRESA").ToString().Trim()
                Nit = dsNIT.Tables(0).Rows(0)("NIT").ToString().Trim()
            End If

            Dim mensaje As String = "el usuario con correo  " & Email &
                              "  perteneciente de la empresa   " & NombreEmpresa &
                              "  con nit  " & Nit &
                              "  cambio la contraseña del sistema"

            Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                       "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                       "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                       "'INFO', '" & nombre & "', 'CAMBIO CLAVE', '" & Nit & "')"

            cls.Ejecutar(logSql)

            If Not String.IsNullOrEmpty(errorCorreo) Then
                lblMensaje.Text = " Contraseña cambiada, pero error al enviar correo: " & errorCorreo
                lblMensaje.ForeColor = System.Drawing.Color.OrangeRed
                Exit Sub
            End If

            Session("MostrarMenu") = "1"
            Response.Redirect("~/Login.aspx", False)
        Catch ex As Exception
            Me.lblMensaje.Text = "Error: " & ex.Message
        End Try
    End Sub
    Private Async Function GetGraphClient() As Task(Of GraphServiceClient)
        Dim querySql As String = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo"
        Dim dsConfig As DataSet = Await Task.Run(Function() cls.CrearDS(querySql))
        Dim tenantId As String = ""
        Dim clientId As String = ""
        Dim clientSecret As String = ""
        Dim correo As String = ""
        If dsConfig IsNot Nothing AndAlso dsConfig.Tables.Count > 0 AndAlso dsConfig.Tables(0).Rows.Count > 0 Then
            Dim row As DataRow = dsConfig.Tables(0).Rows(0)

            tenantId = row("tenantId").ToString()
            clientId = row("clientId").ToString()
            clientSecret = row("clientSecret").ToString()

            correo = row("Correo").ToString()
        End If
        Dim clientSecretCredential As New ClientSecretCredential(
        tenantId,
        clientId,
        clientSecret
    )
        Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
        Return graphClient
    End Function
    Private Async Function EnviarCorreo(ByVal correoDestino As String, ByVal nombre As String) As Task(Of String)
        Try
            Dim querySql As String = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo"
            Dim dsConfig As DataSet = Await Task.Run(Function() cls.CrearDS(querySql))
            Dim correoOrigen As String = ""

            If dsConfig IsNot Nothing AndAlso dsConfig.Tables.Count > 0 AndAlso dsConfig.Tables(0).Rows.Count > 0 Then
                correoOrigen = dsConfig.Tables(0).Rows(0)("Correo").ToString()
            Else
                Return "No se encontró configuración de correo en la base de datos."
            End If

            Dim graphClient As GraphServiceClient = Await GetGraphClient()

            Dim zonaColombia As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
            Dim fechaColombia As DateTime = TimeZoneInfo.ConvertTime(DateTime.UtcNow, zonaColombia)
            Dim fechaExperi As Date = fechaColombia.AddDays(45)

            Dim emailMessage As New Microsoft.Graph.Models.Message() With {
            .Subject = "Servicio de Alertas y Notificaciones F & F Consultores",
            .Body = New Microsoft.Graph.Models.ItemBody() With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content = $"
                <html>
                <head>
                    <style>
                        body {{ font-family:'Google Sans', Roboto, Helvetica, Arial, sans-serif; line-height:1.6; color:#333; margin:0; padding:0; background-color:#f8f1f1; }}
                        .container {{ max-width:500px; margin:20px auto; padding:20px; background-color:white; border:1px solid #ddd; box-shadow:0 2px 5px rgba(0,0,0,0.1); }}
                        .header {{ background-image:radial-gradient(circle at 38.76% 30.53%, #68b6c0 0, #65a3ad 25%, #628f99 50%, #5e7c84 75%, #596a70 100%); color:white; padding:70px; text-align:center; }}
                        .content {{ padding:20px; font-size:16px; }}
                        .footer {{ background-color:#eee; padding:10px; text-align:center; font-size:0.9em; border-radius:0 0 5px 5px; color:#666; }}
                        p {{ margin-bottom:15px; }}
                        strong {{ color:black; font-size:18px; }}
                        .fondo {{ background-color:#f0f0f0; max-width:100%; padding:20px; }}
                    </style>
                </head>
                <body>
                <div class='fondo'>
                    <div class='container'>
                        <div class='header'></div>
                        <div class='content'>
                            <p>¡Hola! {nombre}</p>
                            <p>Queremos informarte que tu contraseña ha sido cambiada exitosamente. Aquí tienes los detalles:</p>
                            <ul>
                                <li>Fecha del cambio: {fechaColombia}</li>
                                <li>Correo electrónico: {correoDestino}</li>
                                <li>Su contraseña expirará: {fechaExperi}</li>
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
            },
            .ToRecipients = New List(Of Microsoft.Graph.Models.Recipient) From {
                New Microsoft.Graph.Models.Recipient() With {
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress() With {
                        .Address = correoDestino
                    }
                }
            }
        }

            Await graphClient.Users(correoOrigen).SendMail.PostAsync(
            New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody() With {
                .Message = emailMessage,
                .SaveToSentItems = True
            }
        )

            Return ""

        Catch ex As Exception
            Return "Error enviando correo via Graph: " & ex.Message
        End Try
    End Function
#End Region
End Class