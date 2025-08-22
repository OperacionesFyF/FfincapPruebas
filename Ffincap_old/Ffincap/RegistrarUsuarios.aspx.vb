Imports System.Data.SqlClient
Imports System.Net
Imports System.Net.Mail
Imports DocumentFormat.OpenXml.Drawing.Diagrams

Public Class RegistrarUsuarios
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Dim empleado As String
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()

            If Not IsPostBack Then
                empleado = Session("emp")


                sql = "SELECT EMPRESA FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
                ds = cls.CrearDS(sql)
                ddlCodEmp.DataSource = ds
                ddlCodEmp.DataTextField = "EMPRESA"
                ddlCodEmp.DataBind()


                sql = "SELECT DESCRIPCION FROM " & database & "..PERFILES"
                ds = cls.CrearDS(sql)
                ddlPerfil.DataSource = ds
                ddlPerfil.DataTextField = "DESCRIPCION"
                ddlPerfil.DataBind()

                Dim empresaStr As String = Session("empresa").ToString()
                Dim empresaCod As Integer = If(IsNumeric(empresaStr), CInt(empresaStr), -1)

                Dim empresasPermitidasFundacion As Integer() = {7, 12, 11, 23, 31, 3, 24, 22, 20, 28, 18, 19, 8, 10, 1, 21, 5, 13}
                Dim empresasPermitidasLasa As Integer() = {34, 30}
                Dim empresasPermitidasGenreal As Integer() = {6, 16}

                Dim listaCodemp As String = ""
                sql = ""

                If empresasPermitidasFundacion.Contains(empresaCod) Then
                    listaCodemp = String.Join(",", empresasPermitidasFundacion)
                ElseIf empresasPermitidasLasa.Contains(empresaCod) Then
                    listaCodemp = String.Join(",", empresasPermitidasLasa)
                ElseIf empresasPermitidasGenreal.Contains(empresaCod) Then
                    listaCodemp = String.Join(",", empresasPermitidasGenreal)
                ElseIf empresaCod = 0 Then
                    sql = "SELECT CODEMP, EMPRESA FROM " & database & "..EMPRESAS ORDER BY EMPRESA"
                    pnlEmpresas.Visible = True
                    lblEmpresas.Visible = True
                Else
                    sql = "SELECT CODEMP, EMPRESA FROM " & database & "..EMPRESAS WHERE CODEMP = " & empresaCod
                End If

                If listaCodemp <> "" AndAlso String.IsNullOrEmpty(sql) Then
                    sql = "SELECT CODEMP, EMPRESA FROM " & database & "..EMPRESAS WHERE CODEMP IN (" & listaCodemp & ") ORDER BY EMPRESA"
                    pnlEmpresas.Visible = True
                    lblEmpresas.Visible = True
                End If


                If Not String.IsNullOrWhiteSpace(sql) Then
                    ds = cls.CrearDS(sql)
                    chkEmpresas.DataSource = ds
                    chkEmpresas.DataTextField = "EMPRESA"
                    chkEmpresas.DataValueField = "CODEMP"
                    chkEmpresas.DataBind()
                End If


                If Not String.IsNullOrEmpty(empleado) Then
                    hdfUsuario.Value = empleado
                    cargardetalle()
                End If

                Session.Remove("emp")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


#End Region
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim nuevoRegistro As Boolean = (hdfUsuario.Value = "0")
            Dim email As String = txtEmail.Text.Trim
            Dim nombre As String = txtNombre.Text.Trim.ToUpper()
            Dim telefono As String = txtTelefono.Text.Trim
            Dim perfilSeleccionado As String = ddlPerfil.SelectedValue
            Dim empresaSeleccionada As String = ddlCodEmp.SelectedValue
            Dim activo As Boolean = checkActivo.Checked
            Dim inactivo As Boolean = checkInactivo.Checked
            Dim activodfa As Boolean = checkActivoDFA.Checked
            Dim inactivodfa As Boolean = checkInactivoDFA.Checked

            If activodfa AndAlso inactivodfa Then
                reportarAdvertencia("Debe seleccionar solo un estado para el usuario.")
                Exit Sub
            End If

            Dim DFA As Integer = If(activodfa, 1, 0)

            If String.IsNullOrWhiteSpace(email) OrElse String.IsNullOrWhiteSpace(nombre) OrElse
           String.IsNullOrWhiteSpace(telefono) OrElse perfilSeleccionado = "" OrElse
           empresaSeleccionada = "" OrElse (Not activo AndAlso Not inactivo) Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If

            If activo AndAlso inactivo Then
                reportarAdvertencia("Debe seleccionar solo un estado para el usuario.")
                Exit Sub
            End If

            Dim estado As Integer = If(activo, 1, 0)

            sql = $"SELECT * FROM {database}..usuarios WHERE EMAIL = '{email}'"
            ds = cls.CrearDS(sql)
            Dim existeUsuario As Boolean = ds.Tables(0).Rows.Count = 1

            sql = $"SELECT codemp FROM {database}..empresas WHERE EMPRESA = '{empresaSeleccionada}'"
            Dim codigoempresa As Integer = Convert.ToInt32(cls.CrearDS(sql).Tables(0).Rows(0)("codemp"))

            sql = $"SELECT idperfil FROM {database}..PERFILES WHERE descripcion = '{perfilSeleccionado}'"
            Dim perfil As Integer = Convert.ToInt32(cls.CrearDS(sql).Tables(0).Rows(0)("idperfil"))


            Dim empresasSeleccionadas As New List(Of String)
            For Each item As ListItem In chkEmpresas.Items
                If item.Selected Then
                    empresasSeleccionadas.Add(item.Value)
                End If
            Next

            If Not empresasSeleccionadas.Contains(codigoempresa.ToString()) Then
                empresasSeleccionadas.Add(codigoempresa.ToString())
            End If

            Dim empresasSeleccionadasString As String = String.Join(",", empresasSeleccionadas.Distinct())

            If nuevoRegistro Then
                If existeUsuario Then
                    reportarError("Ya existe el usuario.")
                Else
                    sql = $"INSERT INTO {database}..USUARIOS (EMAIL, IDPERFIL, CLAVE, CAMBIARCLAVE, NOMBRE, NUMTEL, ESTADO, CODEMP, CODEMP_SELECCIONADAS, DFA) " &
                      $"VALUES ('{email}', {perfil}, '', 1, '{nombre}', '{telefono}', {estado}, {codigoempresa}, '{empresasSeleccionadasString}', {DFA})"
                    cls.Ejecutar(sql)
                    ocultarProcesamientoOk()
                    reportarExito("Se registró correctamente el empleado.")
                    ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoUsuarios.aspx'; }, 3000);", True)
                    EnviarCorreo(email, nombre)
                End If
            Else
                sql = $"UPDATE {database}..USUARIOS SET " &
                  $"NOMBRE = '{nombre.Replace("'", "''")}', " &
                  $"NUMTEL = '{telefono.Replace("'", "''")}', " &
                  $"IDPERFIL = {perfil}, " &
                  $"CODEMP = {codigoempresa}, " &
                  $"ESTADO = {estado}, " &
                  $"DFA = {DFA}, " &
                  $"CODEMP_SELECCIONADAS = '{empresasSeleccionadasString}' " &
                  $"WHERE EMAIL = '{Me.hdfUsuario.Value.Replace("'", "''")}'"
                cls.Ejecutar(sql)
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente.")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoUsuarios.aspx'; }, 3000);", True)
            End If

        Catch ex As Exception
            reportarError(ex.Message)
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

            Using smtp As New SmtpClient(host)
                smtp.Port = puerto
                smtp.Credentials = New NetworkCredential(correoOrigen, clave)
                smtp.EnableSsl = True

                Using mensaje As New MailMessage()
                    mensaje.From = New MailAddress(correoOrigen, "F Y F Consultores - Notificaciones")
                    mensaje.To.Add(correoDestino)
                    mensaje.IsBodyHtml = True
                    mensaje.Subject = "Servicio de Alertas y Notificaciones  F & F Consultores"
                    mensaje.BodyEncoding = System.Text.Encoding.UTF8
                    mensaje.SubjectEncoding = System.Text.Encoding.UTF8
                    Dim safeNombre = System.Net.WebUtility.HtmlEncode(nombre)
                    Dim safeCorreo = System.Net.WebUtility.HtmlEncode(correoDestino)
                    mensaje.Body = $"
                            <html>
                            <head>
                                <style>
                                    body {{
                                        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
                                        background-color: #f4f4f7;
                                        color: #333;
                                        margin: 0;
                                        padding: 0;
                                    }}
                                    .container {{
                                        max-width: 600px;
                                        margin: 40px auto;
                                        background-color: #F8F8FF;
                                        border-radius: 8px;
                                        overflow: hidden;
                                        box-shadow: 0 4px 12px rgba(0,0,0,0.1);
                                    }}
                                    .header {{
                                        background-color: #0078D4;
                                        color: #fff;
                                        text-align: center;
                                        padding: 40px 20px;
                                    }}
                                    .header h1 {{
                                        margin: 0;
                                        font-size: 24px;
                                    }}
                                    .content {{
                                        padding: 30px 40px;
                                        font-size: 16px;
                                        line-height: 1.6;
                                    }}
                                    .button {{
                                        display: inline-block;
                                        margin: 20px 0;
                                        padding: 12px 20px;
                                        background-color: #0078D4;
                                        color: #fff !important;
                                        text-decoration: none;
                                        border-radius: 5px;
                                        font-weight: bold;
                                    }}
                                    .footer {{
                                        text-align: center;
                                        padding: 15px;
                                        font-size: 13px;
                                        color: #999;
                                        background-color: #f0f0f0;
                                    }}
                                </style>
                            </head>
                            <body>
                                <div class='container'>
                                    <div class='header'>
                                        <h1>Bienvenido a Milo</h1>
                                    </div>
                                    <div class='content'>
                                        <p>¡Hola <strong>{safeNombre}</strong>!</p>
                                        <p>Se ha generado un usuario para ti en la plataforma <strong>Milo</strong>.</p>
                                        <p>Puedes acceder con las siguientes credenciales temporales:</p>
                                        <p><strong>Usuario:</strong> {safeCorreo}<br/>
                                        <strong>Contraseña temporal:</strong> {safeCorreo}</p>
                                        <p style='margin-top:20px;'>Haz clic en el siguiente botón para acceder a la plataforma y completar tu configuración:</p>
                                        <p style='text-align:center;'>
                                            <a href=""https://gestionintegraldeincapacidades.azurewebsites.net/Login.aspx"" target=""_blank"" class='button'>Acceder a Milo</a>
                                        </p>
                                        <p>Cuando inicies sesión, se te pedirá que cambies la contraseña.</p>
                                        <p>Si tienes dudas o necesitas ayuda, no dudes en contactarnos.</p>
                                    </div>
                                    <div class='footer'>
                                        &copy; 2025 Forero Consultores
                                    </div>
                                </div>
                            </body>
                            </html>"
                    smtp.Send(mensaje)
                End Using
            End Using
        Catch ex As Exception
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
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            sql = "DELETE FROM " & database & "..USUARIOS " &
                 " WHERE EMAIL ='" & Me.hdfUsuario.Value & "' "
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el usuario.")
            ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoUsuarios.aspx'; }, 3000);", True)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargardetalle()
        Try
            sql = $"SELECT USU.email, USU.CODEMP_SELECCIONADAS ,PF.DESCRIPCION AS Perfil, USU.CAMBIARCLAVE, USU.NOMBRE, USU.NUMTEL, USU.ESTADO, EMP.EMPRESA " &
              $"FROM {database}..usuarios USU " &
              $"INNER JOIN {database}..EMPRESAS EMP ON USU.CODEMP = EMP.CODEMP " &
              $"INNER JOIN {database}..PERFILES PF ON PF.IDPERFIL = USU.IDPERFIL " &
              $"WHERE USU.email = '{hdfUsuario.Value}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontraron datos del usuario.")
                Exit Sub
            End If
            Dim row = ds.Tables(0).Rows(0)
            txtEmail.Text = row("email").ToString()
            txtNombre.Text = row("NOMBRE").ToString()
            txtTelefono.Text = row("NUMTEL").ToString()
            ddlPerfil.SelectedValue = row("Perfil").ToString()
            ddlCodEmp.SelectedValue = row("EMPRESA").ToString()
            Dim CODEMP_SELECCIONADAS = row("CODEMP_SELECCIONADAS").ToString()
            checkActivo.Checked = (Convert.ToInt32(row("ESTADO")) = 1)
            checkInactivo.Checked = Not checkActivo.Checked
            txtEmail.Enabled = False
            btnRegistrar.Text = "Actualizar"
            btnEliminar.Visible = True
            sql = $"SELECT EMPRESA FROM {database}..EMPRESAS WHERE CODEMP = '{Session("empresa")}'"
            ds = cls.CrearDS(sql)
            ddlCodEmp.DataSource = ds
            ddlCodEmp.DataTextField = "EMPRESA"
            ddlCodEmp.DataBind()

            sql = $"SELECT CODEMP, EMPRESA FROM {database}..EMPRESAS ORDER BY EMPRESA"
            ds = cls.CrearDS(sql)
            chkEmpresas.DataSource = ds
            chkEmpresas.DataTextField = "EMPRESA"
            chkEmpresas.DataValueField = "CODEMP"
            chkEmpresas.DataBind()
            Dim codempSeleccionadasArray As String() = CODEMP_SELECCIONADAS.Split(","c)

            For Each item As ListItem In chkEmpresas.Items
                If codempSeleccionadasArray.Contains(item.Value) Then
                    item.Selected = True
                End If
            Next
            sql = $"SELECT DESCRIPCION FROM {database}..PERFILES"
            ds = cls.CrearDS(sql)
            ddlPerfil.DataSource = ds
            ddlPerfil.DataTextField = "DESCRIPCION"
            ddlPerfil.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub OcultarControles(ByVal controls As ControlCollection, ByVal prefijos As String())
        For Each ctrl As Control In controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo As String In prefijos
                    If ctrl.ID.StartsWith(prefijo, StringComparison.OrdinalIgnoreCase) Then
                        ctrl.Visible = False
                        Exit For
                    End If
                Next
            End If
            If ctrl.HasControls() Then
                OcultarControles(ctrl.Controls, prefijos)
            End If
        Next
    End Sub
#End Region
#Region "Control Error - Advertencia"
    Private Sub reportarError(ByVal pi_sError As String)
        Try
            Me.lblError.Text = pi_sError
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub
    Private Sub inicializarError()
        Try
            Me.lblError.Visible = False
            Me.imgError.Visible = False
        Catch ex As Exception
            Me.lblError.Text = ex.Message
            Me.lblError.Visible = True
            Me.imgError.Visible = True
        End Try
    End Sub
    Private Sub reportarAdvertencia(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertencia.Text = pi_sMensaje
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub
    Private Sub inicializarAdvertencia()
        Try
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
        Catch ex As Exception
            Me.lblAdvertencia.Text = ex.Message
            Me.lblAdvertencia.Visible = True
            Me.imgAdvertencia.Visible = True
        End Try
    End Sub
    Private Sub reportarExito(ByVal pi_sMensaje As String)
        Try
            Me.lblExito.Text = pi_sMensaje
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
    Private Sub inicializarExito()
        Try
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            Me.lblExito.Text = ex.Message
            Me.lblExito.Visible = True
            Me.imgExito.Visible = True
        End Try
    End Sub
#End Region
End Class