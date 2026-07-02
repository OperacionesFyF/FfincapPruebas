Public Class RegistrarValPosibleExiste
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

#End Region

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then

                If Session("id") IsNot Nothing AndAlso
               Session("cc") IsNot Nothing AndAlso
               Session("fecIni") IsNot Nothing AndAlso
               Session("diasInc") IsNot Nothing AndAlso
               Session("diagnos") IsNot Nothing AndAlso
               Not String.IsNullOrWhiteSpace(Session("id").ToString()) AndAlso
               Not String.IsNullOrWhiteSpace(Session("cc").ToString()) AndAlso
               Not String.IsNullOrWhiteSpace(Session("fecIni").ToString()) AndAlso
               Not String.IsNullOrWhiteSpace(Session("diasInc").ToString()) AndAlso
               Not String.IsNullOrWhiteSpace(Session("diagnos").ToString()) Then
                    sql = "SELECT NIT FROM " & database & "..empresas " &
                      " WHERE CODEMP ='" & Session("empresa") & "'"
                    ds = cls.CrearDS(sql)
                    Dim diasTexto As String = Session("diasInc").ToString().Trim()
                    Dim dias As Double = 0
                    If Not Double.TryParse(diasTexto, dias) Then
                        dias = 0
                    End If
                    Me.hdfNit.Value = ds.Tables(0).Rows(0).Item("NIT").ToString()
                    Me.hdfId.Value = Session("id").ToString()
                    Me.hdfNumeroIdenti.Value = Session("cc").ToString()
                    Me.hdfFecIni.Value = Session("fecIni").ToString()
                    Me.hdfDiasIncap.Value = dias.ToString()
                    Me.hdfDiagnostico.Value = Session("diagnos").ToString()

                    cargardetalle()
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#Region "Acciones objetos"
    Protected Sub btnRegistrar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegistrar.Click
        Try
            Dim fechaIniParsed As DateTime
            If Not DateTime.TryParseExact(Me.hdfFecIni.Value.Trim(), "dd/MM/yyyy",
                                           Globalization.CultureInfo.InvariantCulture,
                                           Globalization.DateTimeStyles.None, fechaIniParsed) Then
                reportarError("Formato de fecha inválido: " & Me.hdfFecIni.Value)
                Exit Sub
            End If

            sql = " UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
            " ESTADO_CARGA = 'Ok' " &
            " WHERE NO_RADICACION = '" & Me.hdfId.Value.ToString().Trim() & "' AND " &
            " NUMERO_IDENTIFICACION = '" & Me.hdfNumeroIdenti.Value.ToString().Trim() & "' AND " &
            " FECHA_INICIO_INCAPACIDAD = '" & fechaIniParsed.ToString("yyyy-MM-dd") & "' AND " &
            " ESTADO_CARGA = 'Posible existe'"
            cls.Ejecutar(sql)
            ocultarProcesamientoOk()
            ocultarMensajes()
            reportarExito("Se actualizó correctamente")
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRepetida_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRepetida.Click
        Try
            Dim fechaIniParsed As DateTime
            If Not DateTime.TryParseExact(Me.hdfFecIni.Value.Trim(), "dd/MM/yyyy",
                                       Globalization.CultureInfo.InvariantCulture,
                                       Globalization.DateTimeStyles.None, fechaIniParsed) Then
                reportarError("Formato de fecha inválido: " & Me.hdfFecIni.Value)
                Exit Sub
            End If

            sql = " UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
        " ESTADO_CARGA = 'Ya fue ingresada' " &
        " WHERE NO_RADICACION = '" & Me.hdfId.Value.ToString().Trim() & "' AND " &
        " NUMERO_IDENTIFICACION = '" & Me.hdfNumeroIdenti.Value.ToString().Trim() & "' AND " &
        " FECHA_INICIO_INCAPACIDAD = '" & fechaIniParsed.ToString("yyyy-MM-dd") & "' AND " &
        " ESTADO_CARGA = 'Posible existe'"
            cls.Ejecutar(sql)

            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           "VALUES ('Actualización a Ya fue ingresada en RADICACIONES_RESULTADO_CARGA para ID: " & Me.hdfId.Value & "', " &
                           "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarEstadoCarga')"
            cls.Ejecutar(logSql)
            ocultarProcesamientoOk()
            ocultarMensajes()
            reportarExito("Se actualizó correctamente")
            Me.btnRegresar.Visible = True
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Dim origen As String = If(Session("origenPosibleExiste") IsNot Nothing, Session("origenPosibleExiste").ToString(), "")
            Session.Remove("origenPosibleExiste")

            Select Case origen
                Case "ProcesoDriveTalma"
                    Response.Redirect("~/ProcesoDriveTalma.aspx?desde=RegistrarEmpleados", False)
                Case "ProcesoDriveFundacion"
                    Response.Redirect("~/ProcesoDriveFundacion.aspx?desde=RegistrarEmpleados", False)
                Case Else
                    Response.Redirect("~/ListadoCargaIncapacidad.aspx", False)
            End Select
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones empleado"
    Private Sub cargardetalle()
        Try
            Dim fechaInicio As DateTime
            If Not DateTime.TryParseExact(Me.hdfFecIni.Value.Trim(),
                                      "dd/MM/yyyy",
                                      Globalization.CultureInfo.InvariantCulture,
                                      Globalization.DateTimeStyles.None,
                                      fechaInicio) Then
                reportarError("Formato de fecha inválido: " & Me.hdfFecIni.Value)
                Exit Sub
            End If

            Dim fechaInicioSql As String = fechaInicio.ToString("yyyy-MM-dd")

            Dim numeroId As String = Me.hdfNumeroIdenti.Value.ToString().Trim()
            Dim nit As String = Me.hdfNit.Value.ToString().Trim()
            Dim idRegistro As String = Me.hdfId.Value.ToString().Trim()
            Dim diasIncap As String = Me.hdfDiasIncap.Value.ToString().Trim()
            Dim diagnostico As String = Me.hdfDiagnostico.Value.ToString().Trim()

            Dim sql = $"SELECT APELLIDOS_NOMBRES FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{numeroId}'"
            Dim ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Me.txtNombrePosExi.Text = ds.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
            End If

            sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES_RESULTADO_CARGA " &
              $"WHERE NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroId}' " &
              $"AND FECHA_INICIO_INCAPACIDAD = '{fechaInicioSql}' AND no_radicacion = '{idRegistro}'"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count > 0 Then
                Dim row = ds.Tables(0).Rows(0)
                Me.txtNumRadicadoPosExi.Text = row("NO_RADICACION").ToString()
                Me.txtNumIdentificacionPosExi.Text = row("NUMERO_IDENTIFICACION").ToString()
                Me.txtNitPosExi.Text = row("NIT").ToString()
                Me.txtDiagnosticoPosExi.Text = row("DIAGNOSTICO").ToString()
                Me.txtFecFFPosExi.Text = Convert.ToDateTime(row("FECHA_RECEPCION")).ToString("yyyy-MM-dd")
                Me.txtFecIniciaPosExi.Text = Convert.ToDateTime(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
                Me.txtFecFinalPosExi.Text = Convert.ToDateTime(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")

                Dim diasTexto As String = row("DIAS_INCAPACIDAD").ToString()
                Me.txtDiasIncPosExi.Text = If(String.IsNullOrWhiteSpace(diasTexto), "0", diasTexto)

                Me.txtOriEnfermedadPosExi.Text = ObtenerDescripcion("ORIGEN_ENFERMEDADES", "DESCRIPCION_ORIGEN_ENFERMEDAD", "ORIGEN_ENFERMEDAD", row("ORIGEN_ENFERMEDAD"))
                Me.txtTipoContinPosExi.Text = ObtenerDescripcion("TIPOS_CONTINGENCIAS", "DESCRIPCION_TIPO_CONTINGENCIA", "TIPO_CONTINGENCIA", row("TIPO_CONTINGENCIA"))
                Me.txtTipoAtePosExi.Text = ObtenerDescripcion("TIPOS_ATENCION", "DESCRIPCION_TIPO_ATENCION", "TIPO_ATENCION", row("TIPO_ATENCION"))
                Me.txtTramitePosExi.Text = ObtenerDescripcion("TRAMITES", "DESCRIPCION_TRAMITE", "TRAMITE", row("TRAMITE"))
            End If

            sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES WHERE " &
              $"(NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroId}' AND FECHA_INICIO_INCAPACIDAD <> '{fechaInicioSql}' AND DateAdd(day, 1, FECHA_INICIO_INCAPACIDAD) = '{fechaInicioSql}' AND DIAS_INCAPACIDAD = '{diasIncap}' AND DIAGNOSTICO = '{diagnostico}') " &
              $"OR (NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroId}' AND FECHA_INICIO_INCAPACIDAD <> '{fechaInicioSql}' AND DateAdd(day, -1, FECHA_INICIO_INCAPACIDAD) = '{fechaInicioSql}' AND DIAS_INCAPACIDAD = '{diasIncap}' AND DIAGNOSTICO = '{diagnostico}') " &
              $"OR (NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{numeroId}' AND FECHA_INICIO_INCAPACIDAD = '{fechaInicioSql}')"

            Debug.WriteLine("CONSULTA DE POSIBLE EXISTE: " & sql)
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count > 0 Then
                Dim row = ds.Tables(0).Rows(0)
                Me.txtNumRadicado.Text = row("NO_RADICACION").ToString()
                Me.txtNumIdentificacion.Text = row("NUMERO_IDENTIFICACION").ToString()
                Me.txtNit.Text = row("NIT").ToString()
                Me.txtDiagnostico.Text = row("DIAGNOSTICO").ToString()
                Me.txtFecFF.Text = Convert.ToDateTime(row("FECHA_RECEPCION")).ToString("yyyy-MM-dd")
                Me.txtFecInicia.Text = Convert.ToDateTime(row("FECHA_INICIO_INCAPACIDAD")).ToString("yyyy-MM-dd")
                Me.txtFecFinal.Text = Convert.ToDateTime(row("FECHA_FIN_INCAPACIDAD")).ToString("yyyy-MM-dd")

                Dim diasTexto As String = row("DIAS_INCAPACIDAD").ToString()
                Me.txtDiasIncPosExi.Text = If(String.IsNullOrWhiteSpace(diasTexto), "0", diasTexto)

                sql = $"SELECT APELLIDOS_NOMBRES FROM {database}..EMPLEADO WHERE NUMERO_IDENTIFICACION = '{row("NUMERO_IDENTIFICACION")}'"
                Dim dsDos = cls.CrearDS(sql)
                If dsDos.Tables(0).Rows.Count > 0 Then
                    Me.txtNombre.Text = dsDos.Tables(0).Rows(0)("APELLIDOS_NOMBRES").ToString()
                End If

                Me.txtOriEnfermedad.Text = ObtenerDescripcion("ORIGEN_ENFERMEDADES", "DESCRIPCION_ORIGEN_ENFERMEDAD", "ORIGEN_ENFERMEDAD", row("ORIGEN_ENFERMEDAD"))
                Me.txtTipoContin.Text = ObtenerDescripcion("TIPOS_CONTINGENCIAS", "DESCRIPCION_TIPO_CONTINGENCIA", "TIPO_CONTINGENCIA", row("TIPO_CONTINGENCIA"))
                Me.txtTipoAte.Text = ObtenerDescripcion("TIPOS_ATENCION", "DESCRIPCION_TIPO_ATENCION", "TIPO_ATENCION", row("TIPO_ATENCION"))
                Me.txtTramite.Text = ObtenerDescripcion("TRAMITES", "DESCRIPCION_TRAMITE", "TRAMITE", row("TRAMITE"))
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Function ObtenerDescripcion(tabla As String, campoDescripcion As String, campoClave As String, valor As Object) As String
        Try
            Dim sql = $"SELECT {campoDescripcion} FROM {database}..{tabla} WHERE {campoClave} = '{valor}'"
            Dim ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                Return ds.Tables(0).Rows(0)(campoDescripcion).ToString()
            End If
        Catch
        End Try
        Return ""
    End Function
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
    Private Sub ocultarMensajes()
        Try
            Me.lblError.Text = ""
            Me.lblError.Visible = False
            Me.imgError.Visible = False
            Me.lblAdvertencia.Text = ""
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
            Me.lblExito.Text = ""
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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