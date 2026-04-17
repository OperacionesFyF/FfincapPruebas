Imports System.Data.SqlClient
Imports System.Threading.Tasks
Imports Azure.Identity
Imports Microsoft.Graph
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
                    Dim NombreEmpresa As String = ""
                    Dim Nit As String = ""
                    Dim sqlNIT As String = "SELECT EMPRESA,NIT FROM " & database & "..empresas WHERE CODEMP = '" & Session("Empresa") & "'"
                    Dim dsNIT As DataSet = cls.CrearDS(sqlNIT)
                    If dsNIT IsNot Nothing AndAlso dsNIT.Tables.Count > 0 AndAlso dsNIT.Tables(0).Rows.Count > 0 Then
                        NombreEmpresa = dsNIT.Tables(0).Rows(0)("EMPRESA").ToString().Trim()
                        Nit = dsNIT.Tables(0).Rows(0)("NIT").ToString().Trim()
                    End If
                    If cambioclave = "1" Then
                        Me.lblMensaje.Text = "Debe cambiar su contraseña."
                        Session("idUsuario") = Me.txtUsuario.Text
                        Session("usuario") = nombre
                        Session("Session_name") = Me.txtUsuario.Text
                        Session("MostrarMenu") = "0"
                        Session("idperfil") = perfil
                        Session("NitE") = Nit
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
                        Session("NitE") = Nit
                        Session("empresa") = empresa
                        Session("MostrarMenu") = "1"
                        Session("Email") = Email
                        Session("EmpresaSelec") = empresaSeleccionada

                        ' ✅ AGREGAR VALIDACIÓN DE HORARIO AQUÍ
                        Dim sqlHorario As String = "SELECT HoraInicio, HoraFin, Lunes, Martes, Miércoles, Jueves, Viernes, Sábado, Domingo " &
                               "FROM HorariosAcceso " &
                               "WHERE idperfil = " & perfil & " AND Activo = 1"
                        Dim dsHorario As DataSet = cls.CrearDS(sqlHorario)

                        If dsHorario IsNot Nothing AndAlso dsHorario.Tables.Count > 0 AndAlso dsHorario.Tables(0).Rows.Count > 0 Then
                            Dim zonaColombia As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
                            Dim horaActual As DateTime = TimeZoneInfo.ConvertTime(DateTime.UtcNow, zonaColombia)
                            Dim row As DataRow = dsHorario.Tables(0).Rows(0)

                            Dim horaInicio As TimeSpan = CType(row("HoraInicio"), TimeSpan)
                            Dim horaFin As TimeSpan = CType(row("HoraFin"), TimeSpan)
                            Dim horaActualSpan As TimeSpan = horaActual.TimeOfDay

                            Dim diaSemana As DayOfWeek = horaActual.DayOfWeek
                            Dim diaPermitido As Boolean = False

                            Select Case diaSemana
                                Case DayOfWeek.Monday
                                    diaPermitido = (row("Lunes") IsNot DBNull.Value AndAlso CBool(row("Lunes")))
                                Case DayOfWeek.Tuesday
                                    diaPermitido = (row("Martes") IsNot DBNull.Value AndAlso CBool(row("Martes")))
                                Case DayOfWeek.Wednesday
                                    diaPermitido = (row("Miércoles") IsNot DBNull.Value AndAlso CBool(row("Miércoles")))
                                Case DayOfWeek.Thursday
                                    diaPermitido = (row("Jueves") IsNot DBNull.Value AndAlso CBool(row("Jueves")))
                                Case DayOfWeek.Friday
                                    diaPermitido = (row("Viernes") IsNot DBNull.Value AndAlso CBool(row("Viernes")))
                                Case DayOfWeek.Saturday
                                    diaPermitido = (row("Sábado") IsNot DBNull.Value AndAlso CBool(row("Sábado")))
                                Case DayOfWeek.Sunday
                                    diaPermitido = (row("Domingo") IsNot DBNull.Value AndAlso CBool(row("Domingo")))
                            End Select

                            If Not diaPermitido OrElse horaActualSpan < horaInicio OrElse horaActualSpan >= horaFin Then
                                Dim horaInicioStr As String = horaInicio.ToString("hh\:mm\:ss")
                                Dim horaFinStr As String = horaFin.ToString("hh\:mm\:ss")

                                lblMensaje.Text = $"Acceso restringido. Solo puede ingresar entre las {horaInicioStr} y las {horaFinStr} en los días habilitados."
                                lblMensaje.ForeColor = System.Drawing.Color.Red

                                Dim mensajeDenegado As String = "Se intento ingresar al sistema el usuario con correo " & Email &
                                  " perteneciente de la empresa " & NombreEmpresa &
                                  " con nit " & Nit &
                                  " - Acceso restringido. Solo puede ingresar entre las " & horaInicioStr & " y las " & horaFinStr
                                Dim logDenegado As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                             "VALUES ('" & mensajeDenegado.Replace("'", "''") & "', " &
                             "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                             "'WARNING', '" & nombre & "', 'ACCESO DENEGADO', '" & Nit & "')"
                                cls.Ejecutar(logDenegado)
                                Return
                            End If
                        End If
                        Dim mensaje As String = "Se ingresa al sistema el usuario con correo  " & Email &
                            "  perteneciente de la empresa   " & NombreEmpresa &
                            "  con nit  " & Nit
                        Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                               "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                               "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                               "'INFO', '" & nombre & "', 'LOGIN', '" & Nit & "')"
                        cls.Ejecutar(logSql)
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
                            Session("NitE") = Nit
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
                                Session("NitE") = Nit
                                Session("EmpresaSelec") = empresaSeleccionada

                                Dim mensaje As String = "Se ingresa al sistema el usuario con correo  " & Email &
                                "  perteneciente de la empresa   " & NombreEmpresa &
                                "  con nit  " & Nit

                                Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                       "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                                       "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                                       "'INFO', '" & nombre & "', 'LOGIN', '" & Nit & "')"

                                cls.Ejecutar(logSql)
                                Response.Redirect("~/ChangeLogin.aspx", False)
                            Else
                                Session("Email") = Email
                                Session("EmpresaSelec") = empresaSeleccionada


                                Dim mensaje As String = "Se ingresa al sistema el usuario con correo  " & Email &
                                "  perteneciente de la empresa   " & NombreEmpresa &
                                "  con nit  " & Nit
                                Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                               "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                                               "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                                               "'INFO', '" & nombre & "', 'LOGIN', '" & Nit & "')"
                                cls.Ejecutar(logSql)

                                Dim sqlHorario As String = "SELECT HoraInicio, HoraFin, Lunes, Martes, Miércoles, Jueves, Viernes, Sábado, Domingo " &
                           "FROM HorariosAcceso " &
                           "WHERE idperfil = " & perfil & " AND Activo = 1"
                                Dim dsHorario As DataSet = cls.CrearDS(sqlHorario)

                                If dsHorario IsNot Nothing AndAlso dsHorario.Tables.Count > 0 AndAlso dsHorario.Tables(0).Rows.Count > 0 Then
                                    Dim zonaColombia As TimeZoneInfo = TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")
                                    Dim horaActual As DateTime = TimeZoneInfo.ConvertTime(DateTime.UtcNow, zonaColombia)

                                    Dim row As DataRow = dsHorario.Tables(0).Rows(0)

                                    ' Leer HoraInicio y HoraFin como TimeSpan
                                    Dim horaInicio As TimeSpan = CType(row("HoraInicio"), TimeSpan)
                                    Dim horaFin As TimeSpan = CType(row("HoraFin"), TimeSpan)
                                    Dim horaActualSpan As TimeSpan = horaActual.TimeOfDay

                                    ' Validar día de la semana
                                    Dim diaSemana As DayOfWeek = horaActual.DayOfWeek
                                    Dim diaPermitido As Boolean = False

                                    Select Case diaSemana
                                        Case DayOfWeek.Monday
                                            diaPermitido = (row("Lunes") IsNot DBNull.Value AndAlso CBool(row("Lunes")))
                                        Case DayOfWeek.Tuesday
                                            diaPermitido = (row("Martes") IsNot DBNull.Value AndAlso CBool(row("Martes")))
                                        Case DayOfWeek.Wednesday
                                            diaPermitido = (row("Miércoles") IsNot DBNull.Value AndAlso CBool(row("Miércoles")))
                                        Case DayOfWeek.Thursday
                                            diaPermitido = (row("Jueves") IsNot DBNull.Value AndAlso CBool(row("Jueves")))
                                        Case DayOfWeek.Friday
                                            diaPermitido = (row("Viernes") IsNot DBNull.Value AndAlso CBool(row("Viernes")))
                                        Case DayOfWeek.Saturday
                                            diaPermitido = (row("Sábado") IsNot DBNull.Value AndAlso CBool(row("Sábado")))
                                        Case DayOfWeek.Sunday
                                            diaPermitido = (row("Domingo") IsNot DBNull.Value AndAlso CBool(row("Domingo")))
                                    End Select

                                    ' Validar hora Y día
                                    If Not diaPermitido OrElse horaActualSpan < horaInicio OrElse horaActualSpan >= horaFin Then
                                        Dim horaInicioStr As String = horaInicio.ToString("hh\:mm\:ss")
                                        Dim horaFinStr As String = horaFin.ToString("hh\:mm\:ss")

                                        lblMensaje.Text = $"Acceso restringido. Solo puede ingresar entre las {horaInicioStr} y las {horaFinStr} en los días habilitados."
                                        lblMensaje.ForeColor = System.Drawing.Color.Red

                                        Dim mensajeDenegado As String = "Se intento ingresar al sistema el usuario con correo " & Email &
              " perteneciente de la empresa " & NombreEmpresa &
              " con nit " & Nit &
              " - Acceso restringido. Solo puede ingresar entre las " & horaInicioStr & " y las " & horaFinStr
                                        Dim logDenegado As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
             "VALUES ('" & mensajeDenegado.Replace("'", "''") & "', " &
             "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
             "'WARNING', '" & nombre & "', 'ACCESO DENEGADO', '" & Nit & "')"
                                        cls.Ejecutar(logDenegado)
                                        Return
                                    End If
                                End If
                                Try
                                    Task.Run(Function() EnviarCorreoReporte(
                                        Session("nombre").ToString(),
                                        Session("CodigoVerificacion").ToString(),
                                        "",
                                        DateTime.Now
                                    ))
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
        End If
        Dim clientSecretCredential As New ClientSecretCredential(
        tenantId,
        clientId,
        clientSecret
    )
        Dim graphClient As New GraphServiceClient(clientSecretCredential, {"https://graph.microsoft.com/.default"})
        Return graphClient
    End Function
    Private Async Function EnviarCorreoReporte(nombre As String, codigo As String, nit As String, fechaSeleccionada As Date) As Task
        Try
            Dim graphClient As GraphServiceClient = Await GetGraphClient()
            Dim correoDestino = TryCast(Session("Email"), String)
            If String.IsNullOrWhiteSpace(correoDestino) Then
                lblError.Text = "No se ha definido un correo de destino en la sesión."
                lblError.Visible = True
                Return
            End If

            Dim contenidoHtml As String = $"
            <html>
            <head>
                <style>
                    body {{
                        font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
                        line-height: 1.6;
                        background-color: #f4f6f9;
                        margin: 0;
                        padding: 0;
                        color: #333;
                    }}
                    .container {{
                        max-width: 520px;
                        margin: 40px auto;
                        background: #fff;
                        border-radius: 12px;
                        box-shadow: 0 6px 18px rgba(0,0,0,0.1);
                        overflow: hidden;
                        border: 1px solid #e5e9f2;
                    }}
                    .header {{
                        background: linear-gradient(135deg, #5DADE2, #2E86C1);
                        color: #fff;
                        padding: 30px 20px;
                        text-align: center;
                    }}
                    .header h1 {{
                        margin: 0;
                        font-size: 24px;
                        font-weight: 600;
                        letter-spacing: 0.5px;
                    }}
                    .content {{
                        padding: 30px 25px;
                        font-size: 16px;
                        color: #444;
                    }}
                    .content p {{
                        margin-bottom: 20px;
                    }}
                    .code-box {{
                        display: inline-block;
                        background: #F4F9FF;
                        border: 2px dashed #2E86C1;
                        border-radius: 8px;
                        font-size: 22px;
                        font-weight: bold;
                        color: #2E86C1;
                        padding: 15px 30px;
                        margin: 20px 0;
                        letter-spacing: 3px;
                    }}
                    .footer {{
                        background: #f7f9fc;
                        padding: 15px 20px;
                        text-align: center;
                        font-size: 13px;
                        color: #777;
                        border-top: 1px solid #e5e9f2;
                    }}
                    .footer p {{
                        margin: 5px 0;
                    }}
                </style>
            </head>
            <body>
                <div class='container'>
                    <div class='header'>
                        <h1>Forero Consultores</h1>
                    </div>
                    <div class='content'>
                        <p>¡Hola <strong>{nombre}</strong>!</p>
                        <p>Para continuar con tu ingreso, utiliza el siguiente código de verificación:</p>
                        <div class='code-box'>{codigo}</div>
                        <p>Este código es válido por un tiempo limitado. Si no solicitaste este código, por favor ignora este mensaje.</p>
                        <p>Gracias por confiar en <strong>Forero Consultores</strong>.</p>
                    </div>
                    <div class='footer'>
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
            Dim mensajeError As String = "Error enviando el correo: " & ex.Message
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "Desconocido")
            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                               "VALUES ('" & mensajeError.Replace("'", "''") & "', '" & fechaActual &
                               "', 'ERROR', '" & usuario.Replace("'", "''") & "', 'Error Azure reporte', '540')"
            cls.Ejecutar(logSql)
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