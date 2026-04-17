Imports System.Threading
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
Public Class VerificarCodigo
    Inherits System.Web.UI.Page
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As EventArgs) Handles Me.Load
        System.Diagnostics.Debug.WriteLine("ID de sesión en VerificarCodigo: " & Session.SessionID)
        If Not IsPostBack Then
            If Session("CodigoVerificacion") Is Nothing OrElse Session("UsuarioValidado") Is Nothing Then
                lblMensaje.Text = "Error: Sesión expirada o inválida."
                Response.Redirect("~/Login.aspx", False)
                Context.ApplicationInstance.CompleteRequest()
            End If
        End If
    End Sub
    Protected Sub btnVerificar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnVerificar.Click
        Try
            Dim sqlNIT As String = "SELECT EMPRESA,NIT FROM " & database & "..empresas WHERE CODEMP = '" & Session("Empresa") & "'"
            Dim dsNIT As DataSet = cls.CrearDS(sqlNIT)
            Dim NombreEmpresa As String = ""
            Dim Nit As String = ""
            Dim Email As String = Session("Email")
            If dsNIT IsNot Nothing AndAlso dsNIT.Tables.Count > 0 AndAlso dsNIT.Tables(0).Rows.Count > 0 Then
                NombreEmpresa = dsNIT.Tables(0).Rows(0)("EMPRESA").ToString().Trim()
                Nit = dsNIT.Tables(0).Rows(0)("NIT").ToString().Trim()
            End If
            Dim codigoIngresado As String = txtCodigo.Text.Trim()
            Dim codigoCorrecto As String = If(Session("CodigoVerificacion") IsNot Nothing, Session("CodigoVerificacion").ToString(), "")
            Dim codigoExpiracion As DateTime = If(Session("CodigoExpiracion") IsNot Nothing, CType(Session("CodigoExpiracion"), DateTime), DateTime.MinValue)
            Dim usuarioValidado As String = If(Session("UsuarioValidado") IsNot Nothing, Session("UsuarioValidado").ToString(), "")
            If DateTime.Now > codigoExpiracion Then
                lblMensaje.Text = "El código ha expirado. Puede solicitar uno nuevo."
                Session("CodigoVerificacion") = Nothing
                Return
            End If
            If codigoIngresado = codigoCorrecto Then
                Session("Autenticado") = True
                Session("CodigoVerificacion") = Nothing
                Session("CodigoExpiracion") = Nothing
                Dim perfil As String = If(Session("perfil") IsNot Nothing, Session("perfil").ToString(), "")
                Dim nombre As String = If(Session("nombre") IsNot Nothing, Session("nombre").ToString(), "")
                Dim empresa As String = If(Session("empresa") IsNot Nothing, Session("empresa").ToString(), "")
                Dim EmpresaS As String = If(Session("EmpresaSelec") IsNot Nothing, Session("EmpresaSelec").ToString(), "")
                Session("idUsuario") = usuarioValidado
                Session("usuario") = nombre
                Session("Session_name") = usuarioValidado
                Session("MostrarMenu") = "1"
                Session("idperfil") = perfil
                Session("empresa") = empresa
                Session("NitE") = Nit
                Session("EmpresaSelec") = EmpresaS
                Response.Redirect("~/VentanaInicialModal.aspx", False)
                Context.ApplicationInstance.CompleteRequest()
                Dim mensaje As String = "el usuario con correo  " & Email &
                              "  perteneciente de la empresa   " & NombreEmpresa &
                              "  con nit  " & Nit &
                              "  realizo la doble verificacion exitosamente"

                Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                       "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                       "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                       "'INFO', '" & nombre & "', '2FA', '" & Nit & "')"

                cls.Ejecutar(logSql)
            Else
                lblMensaje.Text = "Código incorrecto. Inténtelo nuevamente."
                txtCodigo.Text = ""
                System.Diagnostics.Debug.WriteLine("Autenticación Fallida")

            End If
        Catch ex As ThreadAbortException
            System.Diagnostics.Debug.WriteLine("ThreadAbortException detectada y manejada.")
        Catch ex As Exception
            lblMensaje.Text = "Ocurrió un error en la verificación."
            System.Diagnostics.Debug.WriteLine("Error en btnVerificar_Click: " & ex.Message)
        End Try
    End Sub
    Protected Async Sub btnReenvio_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnReenvio.Click
        Try
            Dim usuarioValidado As String = If(Session("UsuarioValidado") IsNot Nothing, Session("UsuarioValidado").ToString(), "")
            If String.IsNullOrEmpty(usuarioValidado) Then
                lblMensaje.Text = "La sesión ha expirado. Vuelva a iniciar sesión para reenviar el código."
                Return
            End If
            Session("MostrarMenu") = "1"
            Dim nuevoCodigo As String = New Random().Next(100000, 999999).ToString()
            Session("CodigoVerificacion") = nuevoCodigo
            Session("CodigoExpiracion") = DateTime.Now.AddMinutes(10)
            Dim correoDestino As String = If(Session("Email") IsNot Nothing, Session("Email").ToString(), "")
            Dim nombre As String = If(Session("nombre") IsNot Nothing, Session("nombre").ToString(), "Usuario")
            If String.IsNullOrEmpty(correoDestino) Then
                lblMensaje.Text = "No se encontró el correo del usuario."
                Return
            End If
            Await EnviarCorreoOAuth2(correoDestino, nombre, nuevoCodigo)
            lblMensaje.Text = "Se ha enviado un nuevo código a su correo."
            System.Diagnostics.Debug.WriteLine("Nuevo código enviado: " & nuevoCodigo)
        Catch ex As Exception
            lblMensaje.Text = "Error al reenviar el código. Inténtelo más tarde."
            System.Diagnostics.Debug.WriteLine("Error en btnReenvio_Click: " & ex.Message)
        End Try
    End Sub
    Private Async Function GetGraphClient() As Task(Of (Client As GraphServiceClient, CorreoEmisor As String))
        sql = "SELECT TOP 1 * FROM " & database & "..ConfiguracionCorreo"
        Dim ds As DataSet = cls.CrearDS(sql)
        Dim tenantId As String = ""
        Dim clientId As String = ""
        Dim clientSecret As String = ""
        Dim correo As String = ""
        If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
            Dim row As DataRow = ds.Tables(0).Rows(0)
            tenantId = row("tenantId").ToString()
            clientId = row("clientId").ToString()
            clientSecret = row("clientSecret").ToString()
            correo = row("Correo").ToString()
        Else
            Throw New Exception("No se encontró configuración de correo en la base de datos.")
        End If
        Dim credential As New ClientSecretCredential(
        tenantId,
        clientId,
        clientSecret
    )
        Dim graphClient As New GraphServiceClient(credential, {"https://graph.microsoft.com/.default"})
        Return (graphClient, correo)
    End Function
    Private Async Function EnviarCorreoOAuth2(correoDestino As String, nombre As String, codigo As String) As Task
        Try
            Dim cfg = Await GetGraphClient()
            Dim graphClient = cfg.Client
            Dim correoEmisor = cfg.CorreoEmisor
            Dim mensaje As New Microsoft.Graph.Models.Message With {
            .Subject = "Servicio de Alertas y Notificaciones F & F Consultores",
            .Body = New Microsoft.Graph.Models.ItemBody With {
                .ContentType = Microsoft.Graph.Models.BodyType.Html,
                .Content = $"
            <html> 
            <head>
                <style>
                    body {{
                        font-family:'Google Sans', Roboto, RobotoDraft, Helvetica, Arial, sans-serif;
                        line-height: 1.6;
                        color: #333;
                        margin: 0;
                        padding: 0;
                        background-color: #f8f1f1;
                    }}
                    .container {{
                        max-width: 500px;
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
                    .fondo {{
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
                            <p>Falta poco para ingresar a tu cuenta. Ingresa el siguiente código de verificación para completar el proceso: <strong>{codigo}</strong></p>
                            <p>Este código es válido por un tiempo limitado. Si no solicitaste este código, ignora este mensaje.</p>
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
                New Microsoft.Graph.Models.Recipient With {
                    .EmailAddress = New Microsoft.Graph.Models.EmailAddress With {.Address = correoDestino}
                }
            }
        }

            Dim sendMailBody As New Microsoft.Graph.Users.Item.SendMail.SendMailPostRequestBody With {
            .Message = mensaje,
            .SaveToSentItems = True
        }


            Await graphClient.Users(correoEmisor).SendMail.PostAsync(sendMailBody)
        Catch ex As Exception

            Me.lblMensaje.Text = "Error enviando el correo: " & ex.Message
        End Try

    End Function

End Class
