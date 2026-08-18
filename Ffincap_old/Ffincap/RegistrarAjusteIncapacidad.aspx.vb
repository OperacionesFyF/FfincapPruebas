Imports System.Data.SqlClient

Public Class RegistrarAjusteIncapacidad
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString

    ' ============================================================
    ' MÉTODO DE AUDITORÍA PARA REGISTRAR ACCIONES
    ' ============================================================

    Private Sub RegistrarAccionUsuario(accion As String, Optional cantidad As Integer = 1)
        Try
            Dim usuario As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "ANONIMO")
            Dim fechaHoy As Date = Date.Today

            Dim columna As String = ""

            Select Case accion
            ' === CAMBIOS DE ESTADO ===
                Case "ESTADO_1" : columna = "CANT_ESTADO_1"
                Case "ESTADO_2" : columna = "CANT_ESTADO_2"
                Case "ESTADO_3" : columna = "CANT_ESTADO_3"
                Case "ESTADO_4" : columna = "CANT_ESTADO_4"
                Case "ESTADO_5" : columna = "CANT_ESTADO_5"
                Case "ESTADO_6" : columna = "CANT_ESTADO_6"
                Case "ESTADO_7" : columna = "CANT_ESTADO_7"
                Case "ESTADO_9" : columna = "CANT_ESTADO_9"
                Case "ESTADO_10" : columna = "CANT_ESTADO_10"
                Case "ESTADO_11" : columna = "CANT_ESTADO_11"
                Case "ESTADO_12" : columna = "CANT_ESTADO_12"   ' ← NUEVO
                Case "ESTADO_14" : columna = "CANT_ESTADO_14"   ' ← NUEVO

            ' === OTRAS ===
                Case "REGISTRO_NUEVO" : columna = "CANT_REGISTROS_NUEVOS"
                Case "ACTUALIZACION" : columna = "CANT_ACTUALIZACIONES"
                Case "PDF_SUBIDO" : columna = "CANT_PDF_SUBIDOS"
                Case "PDF_DESCARGADO" : columna = "CANT_PDF_DESCARGADOS"

                Case Else : Return
            End Select

            Dim sqlAud As String = $"
            IF EXISTS (SELECT 1 FROM AUDITORIA_ACCIONES_USUARIO 
                       WHERE USUARIO = @usuario AND FECHA = @fecha)
            BEGIN
                UPDATE AUDITORIA_ACCIONES_USUARIO 
                SET 
                    {columna} = {columna} + @cantidad,
                    TOTAL_ACCIONES = TOTAL_ACCIONES + @cantidad,
                    ULTIMA_ACTUALIZACION = SWITCHOFFSET(GETDATE(), '-05:00')
                WHERE USUARIO = @usuario AND FECHA = @fecha
            END
            ELSE
            BEGIN
                INSERT INTO AUDITORIA_ACCIONES_USUARIO (
                    USUARIO, FECHA, {columna}, TOTAL_ACCIONES, ULTIMA_ACTUALIZACION
                )
                VALUES (@usuario, @fecha, @cantidad, @cantidad, SWITCHOFFSET(GETDATE(), '-05:00'))
            END
        "

            Dim parametros As New List(Of SqlParameter)()
            parametros.Add(New SqlParameter("@usuario", usuario))
            parametros.Add(New SqlParameter("@fecha", fechaHoy))
            parametros.Add(New SqlParameter("@cantidad", cantidad))
            cls.EjecutarConParametros(sqlAud, parametros)

        Catch ex As Exception
            ' Log silencioso
        End Try
    End Sub
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            Dim numeroRadicado As String
            Dim numIdPago As String = Session("numIdPago")
            Dim Tramite As String = Session("TramiteE")
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            inicializarAdvertenciaDos()
            inicializarErrorDos()
            inicializarExitoDos()
            If Not IsPostBack Then
                numeroRadicado = Session("numRadicado")

                If Tramite = "AjusteAutorizado" Then
                    sql = "SELECT * FROM " & database & "..RTAEPS" &
                       " WHERE NUMRAD = '" & numeroRadicado & "'"
                    ds = cls.CrearDS(sql)
                    pnlHistorial.Visible = False
                    Me.txtFechaPagos.Visible = False
                    lblPago.Visible = False
                    lblPagoA.Visible = False
                    Me.txtFechaPago.Visible = False
                Else
                    sql = "SELECT * FROM " & database & "..HISPAGOS" &
                        " WHERE NUMRAD = '" & numeroRadicado & "'" &
                         "AND IDPAGO = '" & numIdPago & "'"
                    ds = cls.CrearDS(sql)
                    cargarListado()
                End If
                Me.txtTotalDiasRecon.Text = ds.Tables(0).Rows(0)("NUMDIAREC").ToString()
                Me.txtTotalValorPagado.Text = ds.Tables(0).Rows(0)("VALAPR").ToString()
                If Not IsDBNull(ds.Tables(0).Rows(0)("FECCOB")) Then
                    Dim fecha As DateTime = Convert.ToDateTime(ds.Tables(0).Rows(0)("FECCOB"))
                    Me.txtFechaCobro.Text = fecha.ToString("dd/MM/yyyy")
                Else
                    Me.txtFechaCobro.Text = ""
                End If
                Me.txtNumComprobante.Text = ds.Tables(0).Rows(0)("NUMCOMPAG").ToString()
                Me.txtFechaPago.Text = ds.Tables(0).Rows(0)("FECPAG").ToString()
                Me.txtMumAutPag.Text = ds.Tables(0).Rows(0)("NUMAUTPAG").ToString()
                Me.txtObservacion.Text = ds.Tables(0).Rows(0)("OBSERV").ToString()
            End If
        Catch ex As Exception
            reportarErrorDos(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnAjustar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAjustar.Click
        Try
            Dim noRadicacion As String
            Dim numdiarecInicial As Integer = 0
            Dim valaprInicial As Integer = 0
            Dim numdiarecNuevo As Integer = 0
            Dim valaprNuevo As Integer = 0
            Dim valaprViejo As Integer = 0
            Dim valorEsperado As Integer = 0
            Dim estadoIncap As String = ""
            Dim numautpag As String = ""
            Dim feccob As String = ""
            Dim numcompag As String = ""
            Dim fecpag As String = ""
            Dim numIdPago As String = Session("numIdPago")
            Dim nombre As String = Session("nombre")
            Dim tramite As String = Session("tramite")
            Dim colombiaFecha As DateTime = DateTime.UtcNow.AddHours(-5)
            Dim fechaCobro As String = If(String.IsNullOrWhiteSpace(Me.txtFechaCobros.Text), "NULL", "'" & CDate(Me.txtFechaCobros.Text).ToString("yyyy-MM-dd") & "'")
            Dim fechaPago As String = If(String.IsNullOrWhiteSpace(Me.txtFechaPagos.Text), "NULL", "'" & CDate(Me.txtFechaPagos.Text).ToString("yyyy-MM-dd") & "'")
            If Me.txtTotalDiasRecones.Text.Trim() = "" Or Me.txtTotalValorPagados.Text.Trim() = "" Or Me.txtObservaciones.Text.Trim() = "" Then
                reportarAdvertencia("Todos los campos deben estar completos.")
                Exit Sub
            End If
            Dim numRadicado As String = Session("numRadicado")
            sql = "SELECT ESTADO_INCAPACIDAD, VALINC, NO_RADICACION FROM " & database & "..RADICACIONES WHERE NUMRAD = '" & numRadicado & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                noRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                estadoIncap = ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString()
                valorEsperado = If(IsDBNull(ds.Tables(0).Rows(0)("VALINC")), 0, Integer.Parse(ds.Tables(0).Rows(0)("VALINC")))
            End If
            sql = "SELECT * FROM " & database & "..RTAEPS WHERE NUMRAD = '" & numRadicado & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                numdiarecInicial = If(IsDBNull(ds.Tables(0).Rows(0)("NUMDIAREC")), 0, Integer.Parse(ds.Tables(0).Rows(0)("NUMDIAREC")))
                valaprInicial = If(IsDBNull(ds.Tables(0).Rows(0)("VALAPR")), 0, Integer.Parse(ds.Tables(0).Rows(0)("VALAPR")))
            End If
            valaprViejo = Integer.Parse(Me.txtTotalValorPagados.Text.Trim())
            numdiarecNuevo = numdiarecInicial + Integer.Parse(Me.txtTotalDiasRecones.Text.Trim())
            valaprNuevo = valaprInicial + valaprViejo
            If estadoIncap = "5" Or estadoIncap = "10" Then
                sql = "UPDATE " & database & "..RTAEPS SET " &
                  "NUMDIAREC = " & numdiarecNuevo & ", " &
                  "VALAPR = " & valaprNuevo & ", " &
                  "OBSERV = '" & Replace(Me.txtObservaciones.Text.Trim(), "'", "''") & "' " &
                  "WHERE NUMRAD = '" & numRadicado & "'"
                cls.Ejecutar(sql)

                If valorEsperado = 0 Or valorEsperado = 1 Then
                    sql = "UPDATE " & database & "..RADICACIONES SET " &
                      "VALINC = " & valaprNuevo & " " &
                      "WHERE NUMRAD = '" & numRadicado & "' AND NO_RADICACION = '" & noRadicacion & "'"
                    cls.Ejecutar(sql)
                    RegistrarAccionUsuario("ACTUALIZACION")
                    Dim logMessage As String = "Actualización en RADICACIONES. " &
                              "NUMRAD=" & numRadicado & ", " &
                             "NO_RADICACION=" & noRadicacion & ", " &
                             "VALINC=" & valaprNuevo

                    Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                                        "VALUES ('" & logMessage & "', '" & colombiaFecha.ToString("yyyy-MM-dd HH:mm:ss") & "', 'INFO', '" & Session("usuario") & "', 'ActualizarRADICACIONES','" & noRadicacion & "')"
                    Debug.WriteLine("LOG INSERT: " & logSql)
                    cls.Ejecutar(logSql)
                End If
                ocultarProcesamientoOk()
                reportarExito("Se actualizó correctamente")
                Me.btnRegresar.Visible = True
            ElseIf estadoIncap = "7" Or estadoIncap = "11" Or estadoIncap = "14" Then
                sql = "SELECT NUMDIAREC, VALAPR, OBSERV, FECCOB, NUMCOMPAG, FECPAG, NUMAUTPAG " &
                           "FROM " & database & "..HISPAGOS WHERE IDPAGO = '" & numIdPago & "' AND NUMRAD = '" & numRadicado & "'"
                ds = cls.CrearDS(sql)
                Dim observInicial, feccobInicial, numcompagInicial, fecpagInicial, numautpagInicial As String

                If ds.Tables(0).Rows.Count > 0 Then
                    Dim row = ds.Tables(0).Rows(0)
                    numdiarecInicial = If(IsDBNull(row("NUMDIAREC")), "0", row("NUMDIAREC").ToString())
                    valaprInicial = If(IsDBNull(row("VALAPR")), "0", row("VALAPR").ToString())
                    observInicial = If(IsDBNull(row("OBSERV")), "", row("OBSERV").ToString())
                    feccobInicial = If(IsDBNull(row("FECCOB")), "", CDate(row("FECCOB")).ToString("yyyy-MM-dd"))
                    numcompagInicial = If(IsDBNull(row("NUMCOMPAG")), "", row("NUMCOMPAG").ToString())
                    fecpagInicial = If(IsDBNull(row("FECPAG")), "", CDate(row("FECPAG")).ToString("yyyy-MM-dd"))
                    numautpagInicial = If(IsDBNull(row("NUMAUTPAG")), "", row("NUMAUTPAG").ToString())
                End If
                sql = "UPDATE " & database & "..HISPAGOS SET " &
                      "NUMDIAREC = NUMDIAREC + " & Val(Me.txtTotalDiasRecones.Text) & ", " &
                      "VALAPR = VALAPR + " & Val(Me.txtTotalValorPagados.Text) & ", " &
                      "OBSERV = '" & Replace(Me.txtObservaciones.Text.Trim(), "'", "''") & "', " &
                      "FECCOB = " & fechaCobro & ", " &
                      "NUMCOMPAG = '" & Replace(Me.txtNumComprobantes.Text.Trim(), "'", "''") & "', " &
                      "FECPAG = " & fechaPago & ", " &
                      "NUMAUTPAG = '" & Replace(Me.txtMumAutPags.Text.Trim(), "'", "''") & "', " &
                      "FECHA_MODIFICACION = '" & colombiaFecha.ToString("yyyy-MM-dd HH:mm:ss") & "' " &
                      "WHERE IDPAGO = '" & Replace(numIdPago, "'", "''") & "' " &
                      "AND NUMRAD = '" & Replace(numRadicado, "'", "''") & "'"
                cls.Ejecutar(sql)
                Dim logMessage As String = "Actualización en HISPAGOS - IDPAGO: " & numIdPago &
                " | NUMRAD: " & numRadicado &
                " | Antiguo dias: ~" & numdiarecInicial & "~ nuevos dias " & (Val(numdiarecInicial) + Val(Me.txtTotalDiasRecones.Text)) &
                " | Antiguo pago: ~" & valaprInicial & "~ nuevos pago " & (Val(valaprInicial) + Val(Me.txtTotalValorPagados.Text)) &
                " | Antiguo Observaciones: ~" & observInicial & "~ nuevas Observaciones " & Replace(Me.txtObservaciones.Text.Trim(), "'", "''") &
                " | Antiguo Fecha cobro: ~" & feccobInicial & "~ Nueva fecha cobro " & Replace(Me.txtFechaCobros.Text.Trim(), "'", "''") &
                " | Antiguo comprobante pago: ~" & numcompagInicial & "~ nuevo comprobante pago " & Replace(Me.txtNumComprobantes.Text.Trim(), "'", "''") &
                " | Antiguo fecha cobro: ~" & fecpagInicial & "~ nueva fecha cobro " & Replace(Me.txtMumAutPags.Text.Trim(), "'", "''") &
                " | Antiguo comprobante autorizacion: ~" & numautpagInicial & "~ nuevo comprobante autorizacion " & Replace(Me.txtMumAutPags.Text.Trim(), "'", "''")
                Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " & "VALUES ('" & logMessage.Replace("'", "''") & "', '" & colombiaFecha.ToString("yyyy-MM-dd HH:mm:ss") & "', 'INFO', '" & nombre & "', '" & tramite & "', " & numIdPago & ")"
                cls.Ejecutar(logSql)
                sql = "SELECT NUMDIAREC, VALAPR, ULTNUMDIAREC, OBSERV, ULTVALAPR, FECCOB, NUMCOMPAG, FECPAG, NUMAUTPAG " &
                    "FROM " & database & "..RTAEPS WHERE NUMRAD = '" & numRadicado & "'"
                ds = cls.CrearDS(sql)
                Dim ultnumdiarecInicial As String
                Dim observInicials As String
                Dim ultvalaprInicials As String
                Dim feccobInicials As String
                Dim numcompagInicials As String
                Dim fecpagInicials As String
                Dim numautpagInicials As String
                If ds.Tables(0).Rows.Count > 0 Then
                    Dim row = ds.Tables(0).Rows(0)
                    numdiarecInicial = If(IsDBNull(row("NUMDIAREC")), "NULL", row("NUMDIAREC").ToString())
                    valaprInicial = If(IsDBNull(row("VALAPR")), "NULL", row("VALAPR").ToString())
                    ultnumdiarecInicial = If(IsDBNull(row("ULTNUMDIAREC")), "NULL", row("ULTNUMDIAREC").ToString())
                    observInicials = If(IsDBNull(row("OBSERV")), "NULL", row("OBSERV").ToString())
                    ultvalaprInicials = If(IsDBNull(row("ULTVALAPR")), "NULL", row("ULTVALAPR").ToString())
                    feccobInicials = If(IsDBNull(row("FECCOB")), "NULL", row("FECCOB").ToString())
                    numcompagInicials = If(IsDBNull(row("NUMCOMPAG")), "NULL", row("NUMCOMPAG").ToString())
                    fecpagInicials = If(IsDBNull(row("FECPAG")), "NULL", row("FECPAG").ToString())
                    numautpagInicials = If(IsDBNull(row("NUMAUTPAG")), "NULL", row("NUMAUTPAG").ToString())
                End If
                Dim sqlPagos As String = "SELECT COALESCE(SUM(VALAPR), 0) FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & numRadicado & "'"
                Dim valapr As Double = Convert.ToDouble(cls.EjecutarScalar(sqlPagos))
                Dim sqlNUMDIAREC As String = "SELECT COALESCE(SUM(NUMDIAREC), 0) FROM " & database & "..HISPAGOS WHERE NUMRAD = '" & numRadicado & "'"
                Dim NUMDIARECS As Double = Convert.ToDouble(cls.EjecutarScalar(sqlNUMDIAREC))
                sql = "UPDATE " & database & "..RTAEPS SET " &
                    "NUMDIAREC = " & NUMDIARECS & ", " &
                    "VALAPR = " & valapr & ", " &
                    "ULTNUMDIAREC = '" & Me.txtTotalDiasRecones.Text.Trim() & "', " &
                    "OBSERV = '" & Replace(Me.txtObservaciones.Text.Trim(), "'", "''") & "', " &
                    "ULTVALAPR = '" & Me.txtTotalValorPagados.Text.Trim() & "', " &
                    "FECCOB = " & fechaCobro & ", " &
                    "NUMCOMPAG = '" & Replace(Me.txtNumComprobantes.Text.Trim(), "'", "''") & "', " &
                    "FECPAG = " & fechaPago & ", " &
                    "NUMAUTPAG = '" & Replace(Me.txtMumAutPags.Text.Trim(), "'", "''") & "' " &
                    "WHERE NUMRAD = '" & numRadicado & "'"
                cls.Ejecutar(sql)
                Dim logMessages As String = "Actualización en RTAEPS - NUMRAD: " & numRadicado &
                " | Antiguo dias: ~" & numdiarecInicial & " Nuevos dias: " & Val(Me.txtTotalDiasRecones.Text) &
                " | Antiguo pago: ~" & valaprInicial & "Nuevo pago:" & Val(Me.txtTotalValorPagados.Text) &
                " | Antiguo ultimo dia resgitrado: " & ultnumdiarecInicial & " Nuevo  ultimo dia resgitrado:" & Me.txtTotalDiasRecones.Text.Trim() &
                " | Antigua Observaciones: " & observInicials & " Nuevas Observaciones: " & Replace(Me.txtObservaciones.Text.Trim(), "'", "''") &
                " | Antiguo Ultimo valor pagado: " & ultvalaprInicials & "Nuevo Ultimo valor pagado: " & Me.txtTotalValorPagados.Text.Trim() &
                " | Antiguo fecha cobro: " & feccobInicials & " Nuevo fecha cobro:" & fechaCobro &
                " | Antiguo comprobante: " & numcompagInicials & " Nuevo  comprobante:" & Replace(Me.txtNumComprobantes.Text.Trim(), "'", "''") &
                " | Antiguo fecha pago: " & fecpagInicials & " Nuevo fecha pago: " & fechaPago &
                " | Antiguo Numero autorizacion: " & numautpagInicials & " Nuevo Numero autorizacion: " & Replace(Me.txtMumAutPags.Text.Trim(), "'", "''")
                Dim logSqls As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " & "VALUES ('" & logMessages.Replace("'", "''") & "', '" & colombiaFecha.ToString("yyyy-MM-dd HH:mm:ss") & "', 'INFO', '" & nombre & "', '" & tramite & "', " & numRadicado & ")"
                cls.Ejecutar(logSqls)
                Dim sqlValinc As String = "SELECT VALINC FROM " & database & "..RADICACIONES WHERE NUMRAD = '" & numRadicado & "'"
                Dim valinc As Double = Convert.ToDouble(cls.EjecutarScalar(sqlValinc))
                Dim variacionCincoPorc As Double = valinc * 0.05

                Dim nuevoEstado As String
                If estadoIncap = "14" Then
                    nuevoEstado = "14"
                    RegistrarAccionUsuario("ESTADO_14")
                Else
                    nuevoEstado = If(valapr >= (valinc - variacionCincoPorc), "7", "11")
                    If nuevoEstado = "7" Then
                        RegistrarAccionUsuario("ESTADO_7")
                    Else
                        RegistrarAccionUsuario("ESTADO_11")
                    End If
                End If
                sql = "UPDATE " & database & "..RADICACIONES SET ESTADO_INCAPACIDAD = '" & nuevoEstado & "' WHERE NUMRAD = '" & numRadicado & "'"
                cls.Ejecutar(sql)
                RegistrarAccionUsuario("ACTUALIZACION")

                Dim logMessagess As String = "El nuevo estado es : " & nuevoEstado & " numero para la incapacidad con numero de identificacion " & noRadicacion
                Dim logSqlss As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " & "VALUES ('" & logMessagess.Replace("'", "''") & "', '" & colombiaFecha.ToString("yyyy-MM-dd HH:mm:ss") & "', 'INFO', '" & nombre & "', '" & tramite & "', " & noRadicacion & ")"
                cls.Ejecutar(logSqlss)
                ocultarProcesamientoOk()
                cargarListado()
                reportarExito("Se actualizó correctamente")
                Me.btnRegresar.Visible = True
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Response.Redirect("~/ListadoPagosTotales.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
        Catch ex As Exception
            reportarErrorDos(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            Dim ds As DataSet
            Dim numRadicado As String = Session("numRadicado")
            Dim numIdPago As String = Session("numIdPago")
            sql = "SELECT  
    -- Extraer el ID de pago desde el log_message  
   CASE  
        WHEN CHARINDEX('IDPAGO: ', log_message) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('IDPAGO: ', log_message) + LEN('IDPAGO: '),  
                             CHARINDEX('|', log_message, CHARINDEX('IDPAGO: ', log_message)) -  
                             (CHARINDEX('IDPAGO: ', log_message) + LEN('IDPAGO: '))))  
        ELSE NULL  
    END AS IDPAGO,  
CASE  
        WHEN CHARINDEX('IDPAGO: ', log_message) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('IDPAGO: ', log_message) + LEN('IDPAGO: '),  
                             CHARINDEX('|', log_message, CHARINDEX('IDPAGO: ', log_message)) -  
                             (CHARINDEX('IDPAGO: ', log_message) + LEN('IDPAGO: '))))  
        ELSE NULL  
    END AS NO_RADICACION,  
    -- Antiguos días reconocidos  
    CASE  
        WHEN CHARINDEX('~', log_message, CHARINDEX('Antiguo dias:', log_message)) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo dias:', log_message)) + 1,  
                             CHARINDEX('~', log_message, CHARINDEX('~', log_message, CHARINDEX('Antiguo dias:', log_message)) + 1) -  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo dias:', log_message)) - 1))  
        ELSE NULL  
    END AS NUMDIAREC,  
    -- Antiguo pago aprobado  
    CASE  
        WHEN CHARINDEX('~', log_message, CHARINDEX('Antiguo pago:', log_message)) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo pago:', log_message)) + 1,  
                             CHARINDEX('~', log_message, CHARINDEX('~', log_message, CHARINDEX('Antiguo pago:', log_message)) + 1) -  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo pago:', log_message)) - 1))  
        ELSE NULL  
    END AS VALAPR,  
    -- Antiguas observaciones  
    CASE  
        WHEN CHARINDEX('~', log_message, CHARINDEX('Antiguo Observaciones:', log_message)) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo Observaciones:', log_message)) + 1,  
                             CHARINDEX('~', log_message, CHARINDEX('~', log_message, CHARINDEX('Antiguo Observaciones:', log_message)) + 1) -  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo Observaciones:', log_message)) - 1))  
        ELSE NULL  
    END AS OBSERV,  
    -- Antigua fecha de cobro  
    CASE  
        WHEN CHARINDEX('~', log_message, CHARINDEX('Antiguo Fecha cobro:', log_message)) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo Fecha cobro:', log_message)) + 1,  
                             CHARINDEX('~', log_message, CHARINDEX('~', log_message, CHARINDEX('Antiguo Fecha cobro:', log_message)) + 1) -  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo Fecha cobro:', log_message)) - 1))  
        ELSE NULL  
    END AS FECCOB,  
    -- Antiguo comprobante de pago  
    CASE  
        WHEN CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante pago:', log_message)) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante pago:', log_message)) + 1,  
                             CHARINDEX('~', log_message, CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante pago:', log_message)) + 1) -  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante pago:', log_message)) - 1))  
        ELSE NULL  
    END AS NUMCOMPAG,  

    -- Antigua fecha de pago  
    CASE  
        WHEN CHARINDEX('~', log_message, CHARINDEX('Antiguo fecha cobro:', log_message)) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo fecha cobro:', log_message)) + 1,  
                             CHARINDEX('~', log_message, CHARINDEX('~', log_message, CHARINDEX('Antiguo fecha cobro:', log_message)) + 1) -  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo fecha cobro:', log_message)) - 1))  
        ELSE NULL  
    END AS FECPAG,  

    -- Antiguo comprobante de autorización  
    CASE  
        WHEN CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante autorizacion:', log_message)) > 0  
        THEN LTRIM(SUBSTRING(log_message,  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante autorizacion:', log_message)) + 1,  
                             CHARINDEX('~', log_message, CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante autorizacion:', log_message)) + 1) -  
                             CHARINDEX('~', log_message, CHARINDEX('Antiguo comprobante autorizacion:', log_message)) - 1))  
        ELSE NULL  
    END AS NUMAUTPAG,  

    -- Fecha de modificación (cambiada de FECHA_MODIFICACION a Fecha)  
    Fecha  

FROM logs  
WHERE IDENTIFICADOR = '" & numIdPago & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                pnlHistorial.Visible = False
                Exit Sub
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
            pnlHistorial.Visible = True
        Catch ex As Exception
            reportarErrorDos(ex.Message)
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
    Private Sub reportarErrorDos(ByVal pi_sError As String)
        Try
            Me.lblErrorDos.Text = pi_sError
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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
    Private Sub inicializarErrorDos()
        Try
            Me.lblErrorDos.Visible = False
            Me.imgErrorDos.Visible = False
        Catch ex As Exception
            Me.lblErrorDos.Text = ex.Message
            Me.lblErrorDos.Visible = True
            Me.imgErrorDos.Visible = True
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
    Private Sub reportarAdvertenciaDos(ByVal pi_sMensaje As String)
        Try
            Me.lblAdvertenciaDos.Text = pi_sMensaje
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
        Catch ex As Exception
            Me.lblAdvertenciaDos.Text = ex.Message
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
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
    Private Sub inicializarAdvertenciaDos()
        Try
            Me.lblAdvertenciaDos.Visible = False
            Me.imgAdvertenciaDos.Visible = False
        Catch ex As Exception
            Me.lblAdvertenciaDos.Text = ex.Message
            Me.lblAdvertenciaDos.Visible = True
            Me.imgAdvertenciaDos.Visible = True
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
    Private Sub reportarExitoDos(ByVal pi_sMensaje As String)
        Try
            Me.lblExitoDos.Text = pi_sMensaje
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
        Catch ex As Exception
            Me.lblExitoDos.Text = ex.Message
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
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
    Private Sub inicializarExitoDos()
        Try
            Me.lblExitoDos.Visible = False
            Me.imgExitoDos.Visible = False
        Catch ex As Exception
            Me.lblExitoDos.Text = ex.Message
            Me.lblExitoDos.Visible = True
            Me.imgExitoDos.Visible = True
        End Try
    End Sub
#End Region
End Class