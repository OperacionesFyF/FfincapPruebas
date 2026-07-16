Imports System.Data.SqlClient

Public Class RegistrarEmpleados
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try

            Dim regIncapInterac As String = Request.QueryString("regIncapInterac")
            Dim cargaIncap As String = Request.QueryString("cargaIncap")
            Dim tramiteE As String = Session("Tramite")

            Dim cc As String = Session("cc")?.ToString()
            If regIncapInterac = "si" Then
                btnRegresar.Visible = True
            ElseIf cargaIncap = "DesdeCarga" Then
                btnRegresarTres.Visible = True
            ElseIf cargaIncap = "DesdeGestor" Then
                btnRegresarCuatro.Visible = True
                btnRegresar.Visible = False
                btnRegresarDos.Visible = False
            ElseIf Not String.IsNullOrEmpty(hdfEmpleado.Value) Then
                btnRegresarDos.Visible = True
            Else
                btnNuevoRegistro.Visible = True
            End If
            If Not IsPostBack Then
                sql = $"SELECT idperfil FROM usuarios WHERE email = '{Session("Email")}'"
                ds = cls.CrearDS(sql)

                If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    Dim idperfil As Integer = Convert.ToInt32(ds.Tables(0).Rows(0)("idperfil"))
                    If idperfil = 1 And tramiteE = "listadoE" Then
                        btnEliminar.Visible = True
                    Else
                        btnEliminar.Visible = False
                    End If
                Else
                    btnEliminar.Visible = False
                End If
                hdfCargaIncap.Value = Request.QueryString("cargaIncap")
                If Request.UrlReferrer IsNot Nothing Then
                    Session("paginaAnteriorEmpleado") = Request.UrlReferrer.ToString()
                End If
                sql = "SELECT TIPO_IDENTIFICACION FROM " & database & "..TIPOS_IDENTIFICACION"
                ds = cls.CrearDS(sql)
                ddlTipoIdentificacion.DataSource = ds
                ddlTipoIdentificacion.DataTextField = "TIPO_IDENTIFICACION"
                ddlTipoIdentificacion.DataBind()
                sql = "SELECT DESCRIPCION_TIPO_EMPLEADO FROM " & database & "..TIPOS_EMPLEADO"
                ds = cls.CrearDS(sql)
                ddlTipoEmpleado.DataSource = ds
                ddlTipoEmpleado.DataTextField = "DESCRIPCION_TIPO_EMPLEADO"
                ddlTipoEmpleado.DataBind()
                sql = "SELECT NOMBRE_AREA FROM AREAS ORDER BY CASE WHEN AREA = 51 THEN 0 ELSE 1 END, NOMBRE_AREA"
                ds = cls.CrearDS(sql)
                ddlArea.DataSource = ds
                ddlArea.DataTextField = "NOMBRE_AREA"
                ddlArea.DataBind()
                sql = "SELECT NOMBRE_EPS FROM EPSS ORDER BY CASE WHEN EPS = 99 THEN 0 ELSE 1 END, NOMBRE_EPS"
                ds = cls.CrearDS(sql)
                ddlEps.DataSource = ds
                ddlEps.DataTextField = "NOMBRE_EPS"
                ddlEps.DataBind()
                sql = "SELECT NOMBRE_AFP FROM AFPS ORDER BY CASE WHEN AFP = 99 THEN 0 ELSE 1 END, NOMBRE_AFP"
                ds = cls.CrearDS(sql)
                ddlAfp.DataSource = ds
                ddlAfp.DataTextField = "NOMBRE_AFP"
                ddlAfp.DataBind()
                sql = "SELECT NOMBRE_ARL FROM ARLS R LEFT JOIN EMPRESAS S ON R.ARL = S.ARL WHERE CODEMP = '" & Session("empresa") & "'"
                ds = cls.CrearDS(sql)
                ddlArl.DataSource = ds
                ddlArl.DataTextField = "NOMBRE_ARL"
                ddlArl.DataBind()
                If cargaIncap = "si" Or cargaIncap = "DesdeCarga" Or cargaIncap = "DesdeGestor" Then
                    txtNumIdentificacion.Text = cc
                    If Session("ListadoRd") = "listadoCargaPagosN" Then
                        sql = "SELECT EMPRESA FROM " & database & "..EMPRESAS WHERE NIT = '" & Session("NitP") & "'"
                    Else
                        sql = "SELECT EMPRESA FROM " & database & "..EMPRESAS WHERE NIT = '" & Session("nit") & "'"
                    End If
                Else
                    If regIncapInterac = "si" Then
                        hdfEmpleado.Value = cc
                    End If
                    txtNumIdentificacion.Text = cc
                    If Session("ListadoRd") = "listadoCargaPagosN" Then
                        sql = "SELECT EMPRESA FROM " & database & "..EMPRESAS WHERE NIT = '" & Session("NitP") & "'"
                    Else
                        sql = "SELECT EMPRESA FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
                    End If
                End If
                ds = cls.CrearDS(sql)
                ddlNit.DataSource = ds
                ddlNit.DataTextField = "EMPRESA"
                ddlNit.DataBind()
                If Not String.IsNullOrEmpty(cc) Then
                    hdfEmpleado.Value = cc
                    cargardetalle()
                End If
                Session.Remove("cc")
            End If
        Catch ex As Exception
            reportarError("Error en Page_Load: " & ex.Message)
        End Try
    End Sub

#Region "Acciones objetos"
    Protected Sub btnEliminar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnEliminar.Click
        Try
            Dim numIdentificacion As String = txtNumIdentificacion.Text.Trim()
            Dim usuario As String = If(Session("usuario")?.ToString(), "DESCONOCIDO")

            If String.IsNullOrEmpty(numIdentificacion) Then
                reportarError("Número de identificación no válido.")
                Exit Sub
            End If


            Dim sqlNIT As String =
    "SELECT NIT FROM " & database & "..empresas WHERE empresa = @empresa"

            Dim paramNIT As New List(Of SqlParameter) From {
    New SqlParameter("@empresa", SqlDbType.NVarChar, 100) With {.Value = ddlNit.SelectedValue}
}

            Dim dsNIT As DataSet = cls.CrearDSParametros(sqlNIT, paramNIT)

            If dsNIT Is Nothing OrElse dsNIT.Tables.Count = 0 OrElse dsNIT.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontró la empresa seleccionada.")
                Exit Sub
            End If

            Dim nit As String = dsNIT.Tables(0).Rows(0)("NIT").ToString().Trim()

            ' ── 2. Eliminar empleado ────────────────────────────────────────
            Dim sqlDelete As String =
            "DELETE FROM " & database & "..EMPLEADO " &
            "WHERE NUMERO_IDENTIFICACION = @numId AND NIT_EMPRESA = @nit"

            Dim paramsDel As New List(Of SqlParameter) From {
            New SqlParameter("@numId", SqlDbType.NVarChar, 50) With {.Value = numIdentificacion},
            New SqlParameter("@nit", SqlDbType.NVarChar, 20) With {.Value = nit}
        }

            Dim rowsAffected As Integer = cls.EjecutarConParametros(sqlDelete, paramsDel)

            If rowsAffected = 0 Then
                reportarError("No se encontró el empleado o ya fue eliminado.")
                Exit Sub
            End If

            ' ── 3. Log de éxito ────────────────────────────────────────────
            Dim sqlLog As String =
            "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
            "VALUES (@msg, SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time', " &
            "        'INFO', @usuario, 'EliminarEmpleado', @identificador)"

            Dim paramsLog As New List(Of SqlParameter) From {
            New SqlParameter("@msg", SqlDbType.NVarChar, 500) With {
                .Value = $"Se eliminó el empleado con identificación: {numIdentificacion} por el usuario: {usuario}"},
            New SqlParameter("@usuario", SqlDbType.NVarChar, 100) With {.Value = usuario},
            New SqlParameter("@identificador", SqlDbType.NVarChar, 50) With {.Value = numIdentificacion}
        }

            cls.EjecutarConParametros(sqlLog, paramsLog)

            ocultarProcesamientoOk()
            reportarExito("Se eliminó correctamente el perfil seleccionado.")
            ClientScript.RegisterStartupScript(
            Me.GetType(), "RedirectAfterDelay",
            "setTimeout(function() { window.location.href = 'ListadoEmpleados.aspx'; }, 3000);",
            True)

        Catch ex As Exception

            ' ── 4. Log de error ────────────────────────────────────────────
            Dim sqlErrLog As String =
            "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
            "VALUES (@msg, SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time', " &
            "        'ERROR', @usuario, 'EliminarEmpleado')"

            Dim paramsErr As New List(Of SqlParameter) From {
            New SqlParameter("@msg", SqlDbType.NVarChar, 500) With {
                .Value = $"Error al eliminar empleado {txtNumIdentificacion.Text.Trim()}: {ex.Message}"},
            New SqlParameter("@usuario", SqlDbType.NVarChar, 100) With {
                .Value = If(Session("usuario")?.ToString(), "DESCONOCIDO")}
        }

            Try
                cls.EjecutarConParametros(sqlErrLog, paramsErr)
            Catch
            End Try

            reportarError("Ocurrió un error al eliminar el empleado. Por favor contacte al administrador.")
        End Try
    End Sub
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim numIdentificacion As String = txtNumIdentificacion.Text.Trim()
            Dim nitEmpresa As String = ObtenerValor("EMPRESAS", "NIT", "EMPRESA", ddlNit.SelectedValue)
            Dim empleadoExiste As Boolean = ExisteEmpleado(numIdentificacion, nitEmpresa)
            Dim nuevoRegistro As Boolean = Not empleadoExiste
            Dim fechaActualDate As Date = Date.Now
            Dim fechaInicialEps As Date = New Date(fechaActualDate.Year, 1, 1)
            Dim fechaActualFinDate As Date = fechaActualDate.AddDays(1080)
            Dim fechaActual As String = fechaInicialEps.ToString("yyyy-MM-dd")
            If nuevoRegistro Then
                If Not ValidarCampos() Then
                    reportarAdvertencia("Todos los campos deben estar completos.")
                    Exit Sub
                End If
                Dim tipoEmpleado As String = ObtenerValor("TIPOS_EMPLEADO", "TIPO_EMPLEADO", "DESCRIPCION_TIPO_EMPLEADO", ddlTipoEmpleado.SelectedValue)
                Dim area As String = ObtenerValor("AREAS", "AREA", "NOMBRE_AREA", ddlArea.SelectedValue)
                Dim eps As String = ObtenerValor("EPSS", "EPS", "NOMBRE_EPS", ddlEps.SelectedValue)
                Dim afp As String = ObtenerValor("AFPS", "AFP", "NOMBRE_AFP", ddlAfp.SelectedValue)
                Dim arl As String = ObtenerValor("ARLS", "ARL", "NOMBRE_ARL", ddlArl.SelectedValue)
                sql = $"INSERT INTO {database}..EMPLEADO (NIT_EMPRESA, TIPO_EMPLEADO, TIPO_IDENTIFICACION, NUMERO_IDENTIFICACION, APELLIDOS_NOMBRES, FECHA_NACIMIENTO, NO_CARNE, AREA, FECHA_INGRESO, IBC, TURNO, CARGO, CENTRO_COSTO, DIRECCION, TELEFONO, CELULAR, EMAIL, CODEPS, CODAFP, CODARL) VALUES ('{nitEmpresa}', '{tipoEmpleado}', '{ddlTipoIdentificacion.SelectedValue.ToUpper()}', '{numIdentificacion}', '{txtNombre.Text.ToUpper()}', '{txtFecNacimiento.Text}', '{txtNumCarnet.Text}', '{area}', '{txtFecIngreso.Text}', '{txtIbc.Text}', '{txtTurno.Text}', '{txtCargo.Text.ToUpper()}', '{txtCentroCostos.Text}', '{txtDireccion.Text.ToUpper()}', '{txtTelefono.Text}', '{txtCelular.Text}', '{txtEmail.Text}', '{eps}', '{afp}', '{arl}')"
                cls.Ejecutar(sql)
                Dim logMessage As String = $"Se registró un nuevo empleado con identificación: {numIdentificacion}, nombre: {txtNombre.Text.ToUpper()}, NIT: {nitEmpresa}, cargo: {txtCargo.Text.ToUpper()}, centro de costos: {txtCentroCostos.Text}, EPS: {eps}, AFP: {afp}, ARL: {arl}"
                sql = $"INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES ('{logMessage.Replace("'", "''")}', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '{Session("usuario")}', 'RegistrarEmpleado', '{numIdentificacion}')"
                cls.Ejecutar(sql)
                cls.Ejecutar($"UPDATE {database}..HISTORICO_EPSS SET ESTADO = '0' WHERE NUM_IDENTIFICACION_EMPLEADO = '{numIdentificacion}'")
                cls.Ejecutar($"INSERT INTO {database}..HISTORICO_EPSS (NUM_IDENTIFICACION_EMPLEADO, CODEPS, FECHA_INICIAL, FECHA_FINAL, ESTADO) VALUES ('{numIdentificacion}', '{eps}', '{fechaActual}', '{fechaActualFinDate:yyyy-MM-dd}', '1')")
                ocultarProcesamientoOk()
                reportarExito("Se registró correctamente")
                If hdfCargaIncap.Value = "DesdeGestor" Then
                    btnRegresarCuatro.Visible = True
                ElseIf hdfCargaIncap.Value = "DesdeCarga" Then
                    btnRegresarTres.Visible = True
                ElseIf Request.QueryString("regIncapInterac") = "si" Then
                    btnRegresar.Visible = True
                ElseIf Not String.IsNullOrEmpty(hdfEmpleado.Value) AndAlso hdfEmpleado.Value <> "0" Then
                    btnRegresarDos.Visible = True
                Else
                    btnNuevoRegistro.Visible = True
                End If
            Else
                Dim tipoEmpleado As String = ObtenerValor("TIPOS_EMPLEADO", "TIPO_EMPLEADO", "DESCRIPCION_TIPO_EMPLEADO", ddlTipoEmpleado.SelectedValue)
                Dim area As String = ObtenerValor("AREAS", "AREA", "NOMBRE_AREA", ddlArea.SelectedValue)
                Dim eps As String = ObtenerValor("EPSS", "EPS", "NOMBRE_EPS", ddlEps.SelectedValue)
                Dim afp As String = ObtenerValor("AFPS", "AFP", "NOMBRE_AFP", ddlAfp.SelectedValue)
                Dim arl As String = ObtenerValor("ARLS", "ARL", "NOMBRE_ARL", ddlArl.SelectedValue)
                Dim cedulaOriginal As String = If(Not String.IsNullOrEmpty(hdfEmpleado.Value) AndAlso hdfEmpleado.Value <> "0", hdfEmpleado.Value, numIdentificacion)
                sql = $"UPDATE {database}..EMPLEADO SET NIT_EMPRESA='{nitEmpresa}', TIPO_EMPLEADO='{tipoEmpleado}', TIPO_IDENTIFICACION='{ddlTipoIdentificacion.SelectedValue.ToUpper()}', APELLIDOS_NOMBRES='{txtNombre.Text.ToUpper()}', FECHA_NACIMIENTO='{txtFecNacimiento.Text}', NO_CARNE='{txtNumCarnet.Text}', AREA='{area}', FECHA_INGRESO='{txtFecIngreso.Text}', IBC='{txtIbc.Text}', TURNO='{txtTurno.Text}', CARGO='{txtCargo.Text.ToUpper()}', CENTRO_COSTO='{txtCentroCostos.Text}', DIRECCION='{txtDireccion.Text.ToUpper()}', TELEFONO='{txtTelefono.Text}', CELULAR='{txtCelular.Text}', EMAIL='{txtEmail.Text}', CODAFP='{afp}', CODARL='{arl}' WHERE NUMERO_IDENTIFICACION='{cedulaOriginal}'"
                cls.Ejecutar(sql)
                reportarExito("Se Actualizo correctamente")
                ClientScript.RegisterStartupScript(Me.GetType(), "RedirectAfterDelay", "setTimeout(function() { window.location.href = 'ListadoEmpleados.aspx'; }, 3000);", True)
            End If
        Catch ex As Exception
            reportarError("Error al registrar: " & ex.Message)
        End Try
    End Sub
    Private Function ObtenerValor(tabla As String, campoRetorno As String, campoFiltro As String, valorFiltro As String) As String
        Dim sql = $"SELECT {campoRetorno} FROM {database}..{tabla} WHERE {campoFiltro} = '{valorFiltro}'"
        Dim ds = cls.CrearDS(sql)
        Return If(ds.Tables(0).Rows.Count > 0, ds.Tables(0).Rows(0)(campoRetorno).ToString(), "")
    End Function
    Private Function ValidarCampos() As Boolean
        Return Not (ddlNit.SelectedValue = "" Or ddlTipoIdentificacion.SelectedValue = "" Or txtNumIdentificacion.Text = "" Or txtNombre.Text = "" Or ddlTipoEmpleado.SelectedValue = "" Or txtNumCarnet.Text = "" Or ddlEps.SelectedValue = "" Or ddlAfp.SelectedValue = "" Or ddlArl.SelectedValue = "")
    End Function
    Private Function ExisteEmpleado(cedula As String, nitEmpresa As String) As Boolean
        Try
            cedula = cedula.Trim()
            nitEmpresa = nitEmpresa.Trim()

            Dim sql As String = $"SELECT COUNT(*) AS TOTAL FROM {database}..EMPLEADO WHERE NIT_EMPRESA = @nitEmpresa AND NUMERO_IDENTIFICACION = @cedula"

            Dim params As New List(Of SqlParameter) From {
                New SqlParameter("@nitEmpresa", SqlDbType.VarChar, 20) With {.Value = nitEmpresa},
                New SqlParameter("@cedula", SqlDbType.VarChar, 20) With {.Value = cedula}
            }

            Dim ds As DataSet = cls.CrearDSParametros(sql, params)

            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                Return False
            End If

            Dim total As Integer = Convert.ToInt32(ds.Tables(0).Rows(0)("TOTAL"))
            Return total > 0

        Catch ex As Exception
            reportarError("Error al verificar existencia del empleado: " & ex.Message)
            Return False
        End Try
    End Function
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            If Request.QueryString.Item("regIncapInterac") = "si" And Session("ListadoRd") <> "listadoCargaPagosN" Then
                Session("cc") = txtNumIdentificacion.Text
                Response.Redirect("~/RegistrarIncapacidades.aspx?regIncapInterac=si", False)
            ElseIf Session("ListadoRd") = "listadoCargaPagosN" Then
                Response.Redirect("~/RegistrarIncapacidades.aspx?tramite=listadoCargaPagosN", False)
            Else
                Response.Redirect("~/ListadoEmpleados.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresarDos_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresarDos.Click
        Try
            Response.Redirect("~/ListadoEmpleados.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresarTres_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresarTres.Click
        Try
            Response.Redirect("~/ListadoCargaIncapacidad.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresarCuatro_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresarCuatro.Click
        Try
            Response.Redirect("~/ProcesoDriveFundacion.aspx?desde=RegistrarEmpleados", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnNuevoRegistro_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnNuevoRegistro.Click
        Try

            If Request.QueryString("cargaIncap") = "DesdeGestorT" Then
                Response.Redirect("~/ProcesoDriveTalma.aspx?desde=RegistrarEmpleados", False)
            ElseIf Request.QueryString("cargaIncap") = "DesdeGestor" Then
                Response.Redirect("~/ProcesoDriveFundacion.aspx?desde=RegistrarEmpleados", False)
            Else
                Response.Redirect("~/RegistrarEmpleados.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnHisEps_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnHisEps.Click
        Try
            Response.Redirect("~/ListadoHistoricoEps.aspx?iden=" & Me.txtNumIdentificacion.Text, False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegistrarEps_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrarEps.Click
        Try
            Session("cc") = txtNumIdentificacion.Text
            Response.Redirect("~/RegistrarHistoricoEps.aspx?cc=" & txtNumIdentificacion.Text, False)

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub cargardetalle()
        Try
            Dim row As DataRow
            Dim sql As String = $"SELECT * FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{hdfEmpleado.Value}'"
            Dim dsEmpleado = cls.CrearDS(sql)
            If dsEmpleado.Tables(0).Rows.Count = 0 Then Exit Sub
            row = dsEmpleado.Tables(0).Rows(0)
            Dim nitEmpresa = row("NIT_EMPRESA").ToString()
            Dim tipoEmpleado = row("TIPO_EMPLEADO").ToString()
            Dim tipoIdentificacion = row("TIPO_IDENTIFICACION").ToString()
            Dim numeroIdentificacion = row("NUMERO_IDENTIFICACION").ToString()
            Dim nombre = row("APELLIDOS_NOMBRES").ToString()
            Dim area = row("AREA").ToString()
            Dim cargo = row("CARGO").ToString()
            Dim direccion = row("DIRECCION").ToString()
            Dim telefono = row("TELEFONO").ToString()
            Dim celular = row("CELULAR").ToString()
            Dim email = row("EMAIL").ToString()
            Dim afp = row("CODAFP").ToString()
            Dim arl = row("CODARL").ToString()
            Dim eps = row("CODEPS").ToString()
            If Not IsDBNull(row("FECHA_NACIMIENTO")) Then txtFecNacimiento.Text = CDate(row("FECHA_NACIMIENTO")).ToString("yyyy-MM-dd")
            If Not IsDBNull(row("NO_CARNE")) Then txtNumCarnet.Text = CInt(row("NO_CARNE"))
            If Not IsDBNull(row("FECHA_INGRESO")) Then txtFecIngreso.Text = CDate(row("FECHA_INGRESO")).ToString("yyyy-MM-dd")
            If Not IsDBNull(row("IBC")) Then txtIbc.Text = CInt(row("IBC"))
            If Not IsDBNull(row("TURNO")) Then txtTurno.Text = CInt(row("TURNO"))
            If Not IsDBNull(row("CENTRO_COSTO")) Then txtCentroCostos.Text = CInt(row("CENTRO_COSTO"))
            nitEmpresa = cls.CrearDS($"SELECT EMPRESA FROM {database}..EMPRESAS WHERE NIT='{nitEmpresa}'").Tables(0).Rows(0)("EMPRESA").ToString()
            tipoEmpleado = cls.CrearDS($"SELECT DESCRIPCION_TIPO_EMPLEADO FROM {database}..TIPOS_EMPLEADO WHERE TIPO_EMPLEADO ='{tipoEmpleado}'").Tables(0).Rows(0)("DESCRIPCION_TIPO_EMPLEADO").ToString()
            area = cls.CrearDS($"SELECT NOMBRE_AREA FROM {database}..AREAS WHERE AREA ='{area}'").Tables(0).Rows(0)("NOMBRE_AREA").ToString()
            Dim dsAux = cls.CrearDS($"SELECT NOMBRE_EPS FROM {database}..EPSS WHERE EPS ='{eps}'")
            If dsAux.Tables(0).Rows.Count > 0 Then eps = dsAux.Tables(0).Rows(0)("NOMBRE_EPS").ToString()
            afp = cls.CrearDS($"SELECT NOMBRE_AFP FROM {database}..AFPS WHERE AFP ='{afp}'").Tables(0).Rows(0)("NOMBRE_AFP").ToString()
            arl = cls.CrearDS($"SELECT NOMBRE_ARL FROM {database}..ARLS WHERE ARL ='{arl}'").Tables(0).Rows(0)("NOMBRE_ARL").ToString()
            ddlNit.Text = nitEmpresa
            ddlTipoIdentificacion.Text = tipoIdentificacion
            txtNumIdentificacion.Text = numeroIdentificacion
            txtNombre.Text = nombre
            ddlTipoEmpleado.Text = tipoEmpleado
            ddlArea.Text = area
            txtCargo.Text = cargo
            ddlEps.Text = eps
            ddlAfp.Text = afp
            ddlArl.Text = arl
            txtDireccion.Text = direccion
            txtTelefono.Text = telefono
            txtCelular.Text = celular
            txtEmail.Text = email
            ddlEps.Enabled = False
            txtNumIdentificacion.Enabled = False
            btnRegistrar.Text = "Actualizar"
            lblHistoricoEps.Visible = True
            btnHisEps.Visible = True
            Session.Remove("cc")
        Catch ex As Exception
            MsgBox("Error: " & ex.Message)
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