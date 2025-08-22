Imports System.Data.SqlClient
Imports System.Net
Imports System.Net.Mail
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
Imports Microsoft.Graph.Models
Imports Microsoft.Identity.Client
Imports Microsoft.Reporting.Map.WebForms.BingMaps
Imports SixLabors.Fonts.Tables.General
Imports System.IO
Imports System.ComponentModel.DataAnnotations
Public Class Login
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
        If Not IsPostBack AndAlso Request.UrlReferrer Is Nothing Then
            If Session("Autenticado") Is Nothing OrElse Not CBool(Session("Autenticado")) Then
                Session.Abandon()
                Session.Clear()
            End If
        End If
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Async Function btnLogin_Click(ByVal sender As Object, ByVal e As EventArgs) As Task Handles btnLogin.Click
        Try
            Dim password As String = ""
            Dim nombre As String = ""
            Dim cambioclave As String = ""
            Dim perfil As String = ""
            Dim empresa As String = ""
            Dim errorDll As String = ""
            Dim mensajeErrorDll As String = ""
            Dim DFA As String = ""
            Dim Email As String = ""
            Dim estado As String = ""
            Dim empresaSeleccionada As String = ""

            If Me.txtUsuario.Text <> "" AndAlso Me.txtPassword.Text <> "" Then
                If validacionUsuario(Me.txtUsuario.Text, perfil, nombre, password, cambioclave, empresa, DFA, Email, estado, empresaSeleccionada) Then
                    If cambioclave = "1" Then

                        Me.lblMensaje.Text = "Debe cambiar su contraseña."
                        Session("idUsuario") = Me.txtUsuario.Text
                        Session("usuario") = nombre
                        Session("Session_name") = Me.txtUsuario.Text
                        Session("MostrarMenu") = "0"
                        Session("idperfil") = perfil
                        Session("empresa") = empresa
                        Session("Email") = Email
                        Response.Redirect("~/ChangeLogin.aspx", False)

                    ElseIf estado = "0" Then
                        Me.lblMensaje.Text = "Usuario inactivo, por favor comuníquese con su administrador."

                    ElseIf DFA = "0" Then
                        Session("idUsuario") = Me.txtUsuario.Text
                        Session("usuario") = nombre
                        Session("Session_name") = Me.txtUsuario.Text
                        Session("idperfil") = perfil
                        Session("empresa") = empresa
                        Session("MostrarMenu") = "1"
                        Session("Email") = Email
                        Session("EmpresaSelec") = empresaSeleccionada
                        Response.Redirect("~/VentanaInicialModal.aspx", False)

                    Else

                        If validacionLogin.compararCadenas(Me.txtPassword.Text, password, errorDll, mensajeErrorDll) Then
                            Session("CodigoVerificacion") = New Random().Next(100000, 999999).ToString()
                            Session("CodigoExpiracion") = DateTime.Now.AddMinutes(1)
                            Session("UsuarioValidado") = Me.txtUsuario.Text
                            Session("MostrarMenu") = "1"
                            Session("perfil") = perfil
                            Session("nombre") = nombre
                            Session("empresa") = empresa
                            Session("EmpresaSelec") = empresaSeleccionada

                            System.Diagnostics.Debug.WriteLine("Usuario validado: " & Me.txtUsuario.Text)
                            System.Diagnostics.Debug.WriteLine("Perfil: " & perfil)
                            System.Diagnostics.Debug.WriteLine("Empresa: " & empresa)

                            Dim contraseñaExpirada As Boolean = VerificarExpiracionContraseña()

                            If contraseñaExpirada Then
                                System.Diagnostics.Debug.WriteLine("Su contraseña expiró")
                                Session("idUsuario") = Me.txtUsuario.Text
                                Session("usuario") = nombre
                                Session("Session_name") = Me.txtUsuario.Text
                                Session("MostrarMenu") = "0"
                                Session("idperfil") = perfil
                                Session("empresa") = empresa
                                Session("EmpresaSelec") = empresaSeleccionada

                                Response.Redirect("~/ChangeLogin.aspx", False)
                            Else
                                Session("Email") = Email
                                Session("EmpresaSelec") = empresaSeleccionada
                                Try
                                    Task.Run(Function() EnviarCorreoOAuth2(Session("Email").ToString(), Session("nombre").ToString(), Session("CodigoVerificacion").ToString()))

                                Catch ex As Exception

                                    Me.lblMensaje.Text = "Error enviando el correo: " & ex.Message
                                    Return
                                End Try

                                Response.Redirect("~/VerificarCodigo.aspx", True)

                            End If
                        Else
                            Me.lblMensaje.Text = "Login incorrecto."
                        End If
                    End If
                Else
                    Me.lblMensaje.Text = "Usuario no encontrado."
                End If
            Else
                Me.lblMensaje.Text = "Ingrese usuario y contraseña."
            End If
        Catch ex As Exception
            Me.lblMensaje.Text = ex.Message
        End Try
    End Function
    Public Sub EscribirLog(mensaje As String)
        Dim ruta As String = "\\FILE-SERVER\Operaciones\CAREN\logs\Login.log"
        Dim texto As String = $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} - {mensaje}"
        File.AppendAllText(ruta, texto & Environment.NewLine)
    End Sub
    Private Function VerificarExpiracionContraseña() As Boolean
        Dim email As String = If(Session("UsuarioValidado") IsNot Nothing, Session("UsuarioValidado").ToString(), "")
        Dim fechaUltimoCambio As DateTime
        Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString
        Using con As New SqlConnection(connectionString)
            Dim query As String = "SELECT UltimoCambioPassword FROM Usuarios WHERE email = @Email"
            Using cmd As New SqlCommand(query, con)
                cmd.Parameters.AddWithValue("@Email", email)
                con.Open()
                Dim result = cmd.ExecuteScalar()
                If result IsNot DBNull.Value Then
                    fechaUltimoCambio = Convert.ToDateTime(result)
                    Dim diasTranscurridos As Integer = (DateTime.Now - fechaUltimoCambio).Days
                    If diasTranscurridos >= 45 Then
                        Return True
                    End If
                End If
            End Using
        End Using
        Return False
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
            Me.lblMensaje.Text = "No se encontró configuración de correo en la base de datos."
        End If

        Dim clientSecretCredential As New ClientSecretCredential(
        tenantId,
        clientId,
        clientSecret
    )

        Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})

        Return graphClient
    End Function

    Private Async Function EnviarCorreoOAuth2(correoDestino As String, nombre As String, codigo As String) As Task
        Try
            Dim graphClient = Await GetGraphClient()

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

            EscribirLog("Intentando enviar correo a: " & correoDestino)
            Await graphClient.Users(Session("Email")).SendMail.PostAsync(sendMailBody)
            EscribirLog("Correo enviado correctamente a: " & correoDestino)
        Catch ex As Exception
            EscribirLog("Error en EnviarCorreoOAuth2: " & ex.ToString())
            Me.lblMensaje.Text = "Error enviando el correo: " & ex.Message
        End Try

    End Function

#End Region
#Region "Funciones usuario"
    Private Function validacionUsuario(ByVal pi_sUsuario As String, ByRef pi_sPerfil As String,
                                       ByRef pi_sNombre As String, ByRef pi_sPassword As String,
                                       ByRef pi_sCambiaClave As String, ByRef pi_sEmpresa As String, ByRef pi_sDFA As String, ByRef pi_Email As String, ByRef pi_Estado As String, ByRef pi_sEmpresaSeleccionada As String) As Boolean
        Dim vl_bValidacion As Boolean = False
        Try
            sql = "SELECT * FROM " & database & "..usuarios WHERE email = '" & pi_sUsuario & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count <> 0 Then
                pi_sPerfil = ds.Tables(0).Rows(0).Item("idperfil").ToString()
                pi_sNombre = ds.Tables(0).Rows(0).Item("nombre").ToString()
                pi_sPassword = ds.Tables(0).Rows(0).Item("clave").ToString()
                pi_sCambiaClave = ds.Tables(0).Rows(0).Item("cambiarClave").ToString()
                pi_sEmpresa = ds.Tables(0).Rows(0).Item("CODEMP").ToString()
                pi_sDFA = ds.Tables(0).Rows(0).Item("DFA").ToString()
                pi_Email = ds.Tables(0).Rows(0).Item("EMAIL").ToString()
                pi_Estado = ds.Tables(0).Rows(0).Item("ESTADO").ToString()
                pi_sEmpresaSeleccionada = ds.Tables(0).Rows(0).Item("CODEMP_SELECCIONADAS").ToString()
                vl_bValidacion = True
            End If
        Catch ex As Exception
            Throw New Exception(ex.Message)
        End Try
        Return vl_bValidacion
    End Function
#End Region
End Class