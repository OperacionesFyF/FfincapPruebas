Public Class ListadoCargaPagos
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargarListado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnAceptarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnAceptar.Click
        Try
            Dim id As String = Me.hdfId.Value
            Dim nit As String = Me.hdfNit.Value
            Dim noRadicacion As String = Me.hdfNumRadicado.Value
            Dim identificacion As String = Me.hdfNumIdentificacion.Value
            Dim fecInicio As String = Me.hdfFecInicio.Value
            sql = "DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                "WHERE ID = '" & id & "' AND " &
                "NIT = '" & nit & "' AND " &
                "USUARIO_CARGA = '" & Session("usuario") & "' "
            cls.CrearDS(sql)
            cargarListado()
            If identificacion.Trim() <> "" Then
                reportarExito("Se borro correctamente el pago de " & identificacion & " con fecha inicial " & fecInicio)
            Else
                reportarExito("Se borro correctamente el pago.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
        Me.myModal.Style("display") = "none"
    End Sub
    Protected Sub btnCerrarModal_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCerrarModal.Click
        Me.myModal.Style("display") = "none"
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT * " &
                " FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            queryInicio = "SELECT * FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            queryInicioBase = "SELECT * FROM " & database & "..PAGOS_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_INICIO = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusEstado.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " ESTADO_CARGA = '" & Me.txtBusEstado.Text.Trim() & "' "
            End If
            ds = cls.CrearDS(queryInicio)
            If queryInicio = queryInicioBase Then
                ds = cls.CrearDS(queryInicioBase)
            End If
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearIncapacidad_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(10).Text
            If estadoCarga = "No existe incap" Then
                Response.Redirect("~/RegistrarIncapacidades.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Dim identificacion As String = filaSeleccionar.Cells(3).Text
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text
            Dim fechaInicio As DateTime
            Dim fechaFin As DateTime
            Dim fechaCobro As DateTime
            Dim fechaPago As DateTime
            Dim numRad As String
            Dim numeroRadicacion As String
            Dim numDiaRecRtaeps As Integer
            Dim nit As String = filaSeleccionar.Cells(1).Text
            Dim valaprRtaeps As Integer
            Dim valorReconocidoEps As Integer
            Dim valorEsperado As Integer
            Dim variacionCincoPorc As Integer
            Dim cantidadHispagos As Integer
            If estadoCarga = "Ok" Then
                sql = "SELECT * FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                    " WHERE ID ='" & id & "' AND NUMERO_IDENTIFICACION = '" & identificacion & "'"
                ds = cls.CrearDS(sql)
                If DateTime.TryParse(filaSeleccionar.Cells(4).Text.ToString(), fechaInicio) Then
                Else
                    reportarError("No se logró convertir la fecha de inicio: " & filaSeleccionar.Cells(4).Text)
                End If
                If DateTime.TryParse(filaSeleccionar.Cells(5).Text.ToString(), fechaFin) Then
                Else
                    reportarError("No se logró convertir la fecha final: " & filaSeleccionar.Cells(5).Text)
                End If
                If DateTime.TryParse(filaSeleccionar.Cells(8).Text.ToString(), fechaCobro) Then
                Else
                    reportarError("No se logró convertir la fecha de cobro: " & filaSeleccionar.Cells(8).Text)
                End If
                If DateTime.TryParse(filaSeleccionar.Cells(10).Text.ToString(), fechaPago) Then
                Else
                    reportarError("No se logró convertir la fecha pago: " & filaSeleccionar.Cells(10).Text)
                End If
                sql = " SELECT TOP (1) COUNT(*) AS CANTIDAD, NUMRAD, NO_RADICACION, NUMERO_IDENTIFICACION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, ESTADO_INCAPACIDAD, VALINC FROM " & database & "..RADICACIONES " &
                        " WHERE NUMERO_IDENTIFICACION = '" & identificacion & "' AND FECHA_INICIO_INCAPACIDAD = '" &
                        fechaInicio.ToString("yyyy-MM-dd") & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "' AND ESTADO_INCAPACIDAD NOT IN ('8','6') AND NIT = '" & nit &
                        "' GROUP BY NUMRAD, NO_RADICACION, NUMERO_IDENTIFICACION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, ESTADO_INCAPACIDAD, VALINC "
                ds = cls.CrearDS(sql)
                numRad = ds.Tables(0).Rows(0)("NUMRAD").ToString()
                numeroRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    If ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "2" Or ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "12" Then
                        valorEsperado = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim())
                        variacionCincoPorc = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim()) * 0.05
                        sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..HISPAGOS " &
                            "WHERE NUMRAD = '" & ds.Tables(0).Rows(0)("NUMRAD").ToString().Trim() & "'"
                        ds = cls.CrearDS(sql)
                        cantidadHispagos = 0
                        If ds.Tables(0).Rows.Count > 0 Then
                            cantidadHispagos = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                        End If
                        If cantidadHispagos <= 0 Then
                            sql = "INSERT INTO " & database & "..HISPAGOS (NUMLOTE,NUMRAD,NUMDIAREC,VALAPR,NUMAUTPAG,FECCOB,OBSERV,NUMCOMPAG,FECPAG) " &
                                                                            " VALUES " &
                                                                            " ('" & numRad & "', '" & numRad & "', '" &
                                                                            filaSeleccionar.Cells(6).Text.ToString().Trim() & "', '" & filaSeleccionar.Cells(9).Text.ToString().Trim() & "', '" &
                                                                            filaSeleccionar.Cells(7).Text.ToString().Trim() & "', '" & fechaCobro.ToString("yyyy-MM-dd") & "', '" & filaSeleccionar.Cells(11).Text.ToString().Trim() & "', '" &
                                                                            filaSeleccionar.Cells(12).Text.ToString().Trim() & "', '" & fechaPago.ToString("yyyy-MM-dd") & "')"
                            cls.Ejecutar(sql)
                            sql = " SELECT NUMDIAREC, VALAPR FROM " & database & "..RTAEPS " & " WHERE NUMRAD = '" & numRad & "'"
                            ds = cls.CrearDS(sql)
                            numDiaRecRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("NUMDIAREC").ToString().Trim()) + Integer.Parse(filaSeleccionar.Cells(6).Text.ToString().Trim())
                            valaprRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("VALAPR").ToString().Trim()) + Integer.Parse(filaSeleccionar.Cells(9).Text.ToString().Trim())
                            valorReconocidoEps = valaprRtaeps
                            sql = " UPDATE " & database & "..RTAEPS SET " &
                                                                        " NUMDIAREC = '" & numDiaRecRtaeps & "', " &
                                                                        " ULTNUMDIAREC = '" & filaSeleccionar.Cells(6).Text.ToString().Trim() & "', " &
                                                                        " VALAPR = '" & valaprRtaeps & "', " &
                                                                        " ULTVALAPR = '" & filaSeleccionar.Cells(9).Text.ToString().Trim() & "', " &
                                                                        " NUMAUTPAG = '" & filaSeleccionar.Cells(7).Text.ToString().Trim() & "', " &
                                                                        " FECCOB = '" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                                                                        " OBSERV = '" & filaSeleccionar.Cells(11).Text.ToString().Trim() & "', " &
                                                                        " NUMCOMPAG = '" & filaSeleccionar.Cells(12).Text.ToString().Trim() & "', " &
                                                                        " FECPAG = '" & fechaPago.ToString("yyyy-MM-dd") & "' " &
                                                                        " WHERE NUMRAD = '" & numRad & "'"
                            cls.Ejecutar(sql)
                            Dim logMessage As String = "Se insertó un nuevo pago para la incapacidad . " &
                               "con numero de lote=" & numRad & ", " &
                               "numero de radicacion web=" & numRad & ", " &
                               "por =" & filaSeleccionar.Cells(6).Text.ToString().Trim() & ", " &
                               "dias reconocidos por un valor de =" & filaSeleccionar.Cells(9).Text.ToString().Trim() & ", " &
                               "con un numero de autorizacion de pago=" & filaSeleccionar.Cells(7).Text.ToString().Trim() & ", " &
                               "una fecha de cobro=" & fechaCobro.ToString("yyyy-MM-dd") & ", " &
                               "unas observaciones=" & filaSeleccionar.Cells(11).Text.ToString().Trim() & ", " &
                               "un comprobante de pago =" & filaSeleccionar.Cells(12).Text.ToString().Trim() & ", " &
                               "y una fecha de pago=" & fechaPago.ToString("yyyy-MM-dd")
                            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           "VALUES ('" & logMessage & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', '" & numeroRadicacion & "')"
                            cls.Ejecutar(logSql)
                            Dim estado As String = ""
                            If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                                estado = "7"
                            ElseIf valorReconocidoEps < (valorEsperado - variacionCincoPorc) Then
                                estado = "11"
                            End If
                            sql = " UPDATE " & database & "..RADICACIONES SET " &
                                    " ESTADO_INCAPACIDAD = '" & estado & "'" &
                                    " WHERE NO_RADICACION = '" & numeroRadicacion & "' AND " &
                                    " NUMRAD = '" & numRad & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & identificacion.ToString().Trim() & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & CDate(fechaInicio).ToString("yyyy-MM-dd") & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & CDate(fechaFin).ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine("estado: " & estado & "sql:" & sql)
                            cls.Ejecutar(sql)
                            Dim descripcionEstado As String = If(estado = "7", "PAGADA", "CXC PAGO PARCIAL")
                            sql = "UPDATE " & database & "..HISTORIAL_HUSI SET ESTADO_CARGUE_INICIAL = '" & descripcionEstado & "' WHERE NO_RADICACION = '" & Me.hdfNumRadicado.Value & "'"
                            cls.Ejecutar(sql)
                            Dim logMessages As String = "Actualización en RADICACIONES. " &
                               "para la incapacidad con numero de radicacion=" & numeroRadicacion & ", " &
                               "numero de radicacion web=" & numRad & ", " &
                               "para el empleado con numero de identificacion=" & identificacion.ToString().Trim() & ", " &
                               "con una incapacidad que incia el =" & CDate(fechaInicio).ToString("yyyy-MM-dd") & ", " &
                               "y el termina el =" & CDate(fechaFin).ToString("yyyy-MM-dd") & ", " &
                               "y su nuevo estado es =" & estado
                            Dim logSqls As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                           "VALUES ('" & logMessages & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "'CargaPagoa' ,'" & numeroRadicacion & "')"
                            cls.Ejecutar(logSqls)
                            If valorEsperado = 0 Or valorEsperado = 1 Then
                                sql = " UPDATE " & database & "..RADICACIONES SET " &
                                        " VALINC = '" & valaprRtaeps & "' " &
                                        " WHERE NO_RADICACION = '" & numeroRadicacion & "' AND " &
                                        " NUMRAD = '" & numRad & "' AND " &
                                        " NUMERO_IDENTIFICACION = '" & identificacion.ToString().Trim() & "' AND " &
                                        " FECHA_INICIO_INCAPACIDAD = '" & CDate(fechaInicio).ToString("yyyy-MM-dd") & "' AND " &
                                        " FECHA_FIN_INCAPACIDAD = '" & CDate(fechaFin).ToString("yyyy-MM-dd") & "'"
                                cls.Ejecutar(sql)
                            End If
                            mdIncap.ActualizarFecRtaeps(numRad)
                            sql = " DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                                " WHERE ID = '" & id.ToString().Trim() & "' AND " &
                                " NIT = '" & filaSeleccionar.Cells(1).Text.ToString().Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & identificacion.ToString().Trim() & "' AND " &
                                " FECHA_INICIO = '" & fechaInicio.ToString("yyyy-MM-dd") & "' AND " &
                                " FECHA_FIN = '" & fechaFin.ToString("yyyy-MM-dd") & "' AND " &
                                " NO_AUTORIZADOR = '" & filaSeleccionar.Cells(7).Text.ToString().Trim() & "' AND " &
                                " FECHA_COBRO = '" & fechaCobro.ToString("yyyy-MM-dd") & "' AND " &
                                " VALOR_PAGADO = '" & filaSeleccionar.Cells(9).Text.ToString().Trim() & "' AND " &
                                " FECHA_PAGO = '" & fechaPago.ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine(sql)
                            ds = cls.CrearDS(sql)
                            Dim Message As String = "Eliminación en PAGOS_RESULTADO_CARGA. " &
                               "ID=" & id.ToString().Trim() & ", " &
                               "NIT=" & filaSeleccionar.Cells(1).Text.ToString().Trim() & ", " &
                               "NUMERO_IDENTIFICACION=" & identificacion.ToString().Trim() & ", " &
                               "FECHA_INICIO=" & fechaInicio.ToString("yyyy-MM-dd") & ", " &
                               "FECHA_FIN=" & fechaFin.ToString("yyyy-MM-dd") & ", " &
                               "NO_AUTORIZADOR=" & filaSeleccionar.Cells(7).Text.ToString().Trim() & ", " &
                               "FECHA_COBRO=" & fechaCobro.ToString("yyyy-MM-dd") & ", " &
                               "VALOR_PAGADO=" & filaSeleccionar.Cells(9).Text.ToString().Trim() & ", " &
                               "FECHA_PAGO=" & fechaPago.ToString("yyyy-MM-dd")
                            Dim logS As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO,IDENTIFICADOR) " &
                           "VALUES ('" & Message & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'EliminarPAGOS_RESULTADO_CARGA' ,'" & numeroRadicacion & "')"
                            cls.Ejecutar(logS)
                            vertificarCorrecciones()
                            cargarListado()
                            reportarExito("Se cargaron correctamente loas pagos.")
                        Else
                        End If
                    ElseIf ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "11" Then
                        valorEsperado = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim())
                        variacionCincoPorc = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim()) * 0.05
                        sql = " SELECT NUMDIAREC, VALAPR FROM " & database & "..RTAEPS WHERE NUMRAD = '" & numRad & "'"
                        ds = cls.CrearDS(sql)
                        numDiaRecRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("NUMDIAREC").ToString().Trim()) + Integer.Parse(filaSeleccionar.Cells(6).Text.ToString().Trim())
                        valaprRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("VALAPR").ToString().Trim()) + Integer.Parse(filaSeleccionar.Cells(9).Text.ToString().Trim())
                        valorReconocidoEps = valaprRtaeps
                        If ds.Tables(0).Rows.Count = 0 Then
                        Else
                            sql = "INSERT INTO " & database & "..HISPAGOS (NUMLOTE,NUMRAD,NUMDIAREC,VALAPR,NUMAUTPAG,FECCOB,OBSERV,NUMCOMPAG,FECPAG) " &
                                                                            " VALUES " &
                                                                            " ('" & numRad & "', '" & numRad & "', '" &
                                                                            filaSeleccionar.Cells(6).Text.ToString().Trim() & "', '" & filaSeleccionar.Cells(9).Text.ToString().Trim() & "', '" &
                                                                            filaSeleccionar.Cells(7).Text.ToString().Trim() & "', '" & fechaCobro.ToString("yyyy-MM-dd") & "', '" & filaSeleccionar.Cells(11).Text.ToString().Trim() & "', '" &
                                                                            filaSeleccionar.Cells(12).Text.ToString().Trim() & "', '" & fechaPago.ToString("yyyy-MM-dd") & "')"
                            cls.Ejecutar(sql)
                            Dim logMess As String = "Se registro un pago para la incapacidad con numero de radicacion web " & numRad & ", " &
                               "para =" & filaSeleccionar.Cells(6).Text.ToString().Trim() & ", " &
                               "dias reconocidos con un valor de =" & filaSeleccionar.Cells(9).Text.ToString().Trim() & ", " &
                               "con numero de autorizacion de pago=" & filaSeleccionar.Cells(7).Text.ToString().Trim() & ", " &
                               "fecha de cobro=" & fechaCobro.ToString("yyyy-MM-dd") & ", " &
                               "observaciones=" & filaSeleccionar.Cells(11).Text.ToString().Trim() & ", " &
                               "numero de pago=" & filaSeleccionar.Cells(12).Text.ToString().Trim() & ", " &
                               "y fecha de pago=" & fechaPago.ToString("yyyy-MM-dd")
                            Dim log As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                           "VALUES ('" & logMess & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'InsertarHISPAGOS','" & numeroRadicacion & "')"
                            cls.Ejecutar(log)
                            sql = " UPDATE " & database & "..RTAEPS SET " &
                                " NUMDIAREC = '" & numDiaRecRtaeps & "', " &
                                " ULTNUMDIAREC = '" & filaSeleccionar.Cells(6).Text.ToString().Trim() & "', " &
                                " VALAPR = '" & valaprRtaeps & "', " &
                                " ULTVALAPR = '" & filaSeleccionar.Cells(9).Text.ToString().Trim() & "', " &
                                " NUMAUTPAG = '" & filaSeleccionar.Cells(7).Text.ToString().Trim() & "', " &
                                " FECCOB = '" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                                " OBSERV = '" & filaSeleccionar.Cells(11).Text.ToString().Trim() & "', " &
                                " NUMCOMPAG = '" & filaSeleccionar.Cells(12).Text.ToString().Trim() & "', " &
                                " FECPAG = '" & fechaPago.ToString("yyyy-MM-dd") & "' " &
                                " WHERE NUMRAD = '" & numRad & "'"
                            cls.Ejecutar(sql)
                            Dim logMessage As String = "Se autorizo para pago el . " &
                               "numero de radicado=" & numRad & ", " &
                               "NUMDIAREC=" & numDiaRecRtaeps & ", " &
                               "ULTNUMDIAREC=" & filaSeleccionar.Cells(6).Text.ToString().Trim() & ", " &
                               "VALAPR=" & valaprRtaeps & ", " &
                               "ULTVALAPR=" & filaSeleccionar.Cells(9).Text.ToString().Trim() & ", " &
                               "NUMAUTPAG=" & filaSeleccionar.Cells(7).Text.ToString().Trim() & ", " &
                               "FECCOB=" & fechaCobro.ToString("yyyy-MM-dd") & ", " &
                               "OBSERV=" & filaSeleccionar.Cells(11).Text.ToString().Trim() & ", " &
                               "NUMCOMPAG=" & filaSeleccionar.Cells(12).Text.ToString().Trim() & ", " &
                               "FECPAG=" & fechaPago.ToString("yyyy-MM-dd")
                            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                           "VALUES ('" & logMessage & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time') 'INFO', '" & Session("usuario") & "', 'CargaPagos', '" & numeroRadicacion & "')"
                            cls.Ejecutar(logSql)
                            Dim estado As String = ""
                            If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                                estado = "7"
                            ElseIf valorReconocidoEps < (valorEsperado - variacionCincoPorc) Then
                                estado = "11"
                            End If
                            Dim descripcionEstado As String = If(estado = "7", "PAGADA", "CXC PAGO PARCIAL")

                            sql = " UPDATE " & database & "..RADICACIONES SET " &
                                    " ESTADO_INCAPACIDAD = '" & estado & "'" &
                                    " WHERE NO_RADICACION = '" & numeroRadicacion & "' AND " &
                                    " NUMRAD = '" & numRad & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & identificacion.ToString().Trim() & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & CDate(fechaInicio).ToString("yyyy-MM-dd") & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & CDate(fechaFin).ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine("estado: " & estado & "sql:" & sql)
                            cls.Ejecutar(sql)


                            Dim logMessageS As String = "Actualización en RADICACIONES. " &
                               "NO_RADICACION=" & numeroRadicacion & ", " &
                               "NUMRAD=" & numRad & ", " &
                               "NUMERO_IDENTIFICACION=" & identificacion.ToString().Trim() & ", " &
                               "FECHA_INICIO_INCAPACIDAD=" & CDate(fechaInicio).ToString("yyyy-MM-dd") & ", " &
                               "FECHA_FIN_INCAPACIDAD=" & CDate(fechaFin).ToString("yyyy-MM-dd") & ", " &
                               "ESTADO_INCAPACIDAD (Nuevo)=" & estado

                            Dim logSS As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           "VALUES ('" & logMessageS & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarRADICACIONES')"
                            cls.Ejecutar(logSS)

                            sql = "UPDATE " & database & "..HISTORIAL_HUSI SET ESTADO_CARGUE_INICIAL = '" & descripcionEstado & "' WHERE NO_RADICACION = '" & numeroRadicacion & "'"
                            cls.Ejecutar(sql)

                            mdIncap.ActualizarFecRtaeps(numRad)
                            sql = " DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                                " WHERE ID = '" & id.ToString().Trim() & "' AND " &
                                " NIT = '" & filaSeleccionar.Cells(1).Text.ToString().Trim() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & identificacion.ToString().Trim() & "' AND " &
                                " FECHA_INICIO = '" & fechaInicio.ToString("yyyy-MM-dd") & "' AND " &
                                " FECHA_FIN = '" & fechaFin.ToString("yyyy-MM-dd") & "' AND " &
                                " NO_AUTORIZADOR = '" & filaSeleccionar.Cells(7).Text.ToString().Trim() & "' AND " &
                                " FECHA_COBRO = '" & fechaCobro.ToString("yyyy-MM-dd") & "' AND " &
                                " VALOR_PAGADO = '" & filaSeleccionar.Cells(9).Text.ToString().Trim() & "' AND " &
                                " FECHA_PAGO = '" & fechaPago.ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine(sql)
                            ds = cls.CrearDS(sql)
                            vertificarCorrecciones()
                            cargarListado()
                            reportarExito("Se cargaron correctamente loas pagos.")
                        End If
                    End If
                Else
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCorregirFechas_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Dim noRadicado As String = filaSeleccionar.Cells(2).Text
            Dim estadoCarga As String = filaSeleccionar.Cells(13).Text
            If estadoCarga <> "Ok" Then
                Session("noRadicado") = noRadicado
                Session("id") = id
                Response.Redirect("~/RegistrarCorrecCargaPagos.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttEliminar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim identificacion As String = filaSeleccionar.Cells(3).Text
            Dim fecInicio As String = filaSeleccionar.Cells(4).Text
            Me.myModal.Style("display") = "block"
            Me.tituloModal.InnerText = "Eliminar pago"
            Me.textoContenModal.InnerText = "¿Desea borrar el pago de " & identificacion & " con fecha inicial " & fecInicio & " ?"
            Me.hdfId.Value = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Me.hdfNumRadicado.Value = filaSeleccionar.Cells(2).Text
            Me.hdfNumIdentificacion.Value = filaSeleccionar.Cells(3).Text
            Me.hdfFecInicio.Value = filaSeleccionar.Cells(4).Text
            Me.hdfNit.Value = filaSeleccionar.Cells(1).Text
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            sql = "SELECT count(*) Cargados" &
                " FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' and ESTADO_CARGA='Ok'"
            ds = cls.CrearDS(sql)
            Dim cargados As Integer = ds.Tables(0).Rows(0)("Cargados")
            sql = "SELECT * " &
                " FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' and ESTADO_CARGA='Ok'"
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            Dim resultadoCarg As Boolean = False
            For Each row As DataRow In dataTable.Rows
                Dim fechaInicio As DateTime
                Dim fechaFin As DateTime
                Dim fechaCobro As DateTime
                Dim fechaPago As DateTime
                Dim numRad As String
                Dim numeroRadicacion As String
                Dim cantidadHispagos As Integer
                Dim numDiaRecRtaeps As Integer
                Dim valaprRtaeps As Integer
                Dim valorEsperado As Integer = 0
                Dim valorReconocidoEps As Integer = 0
                Dim variacionCincoPorc As Integer = 0
                If DateTime.TryParse(row("FECHA_INICIO").ToString(), fechaInicio) Then
                Else
                    reportarError("No se logró convertir la fecha de inicio: " & row("FECHA_INICIO"))
                End If
                If DateTime.TryParse(row("FECHA_FIN").ToString(), fechaFin) Then
                Else
                    reportarError("No se logró convertir la fecha final: " & row("FECHA_FIN"))
                End If
                If DateTime.TryParse(row("FECHA_COBRO").ToString(), fechaCobro) Then
                Else
                    reportarError("No se logró convertir la fecha de cobro: " & row("FECHA_COBRO"))
                End If
                If DateTime.TryParse(row("FECHA_PAGO").ToString(), fechaPago) Then
                Else
                    reportarError("No se logró convertir la fecha pago: " & row("FECHA_PAGO"))
                End If
                sql = " SELECT TOP (1) COUNT(*) AS CANTIDAD, NUMRAD, NO_RADICACION, NUMERO_IDENTIFICACION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, ESTADO_INCAPACIDAD, VALINC FROM " & database & "..RADICACIONES " &
                    " WHERE NUMERO_IDENTIFICACION = '" & row("NUMERO_IDENTIFICACION") & "' AND FECHA_INICIO_INCAPACIDAD = '" &
                    fechaInicio.ToString("yyyy-MM-dd") & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "' AND ESTADO_INCAPACIDAD NOT IN ('8','6') AND NIT = '" & row("NIT") & "' " &
                    " GROUP BY NUMRAD, NO_RADICACION, NUMERO_IDENTIFICACION, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, ESTADO_INCAPACIDAD, VALINC "
                ds = cls.CrearDS(sql)
                numRad = ds.Tables(0).Rows(0)("NUMRAD").ToString()
                numeroRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                If ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                    If ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "2" Or ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "12" Then
                        valorEsperado = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim())
                        variacionCincoPorc = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim()) * 0.05
                        sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..HISPAGOS" &
                                                                " WHERE NUMRAD = '" & ds.Tables(0).Rows(0)("NUMRAD").ToString().Trim() & "' AND " &
                                                                " NUMDIAREC = '" & row("DIAS_RECONOCIDOS").ToString().Trim() & "' AND " &
                                                                " VALAPR = '" & row("VALOR_PAGADO").ToString().Trim() & "' AND " &
                                                                " NUMAUTPAG = '" & row("NO_AUTORIZADOR").ToString().Trim() & "' AND " &
                                                                " FECCOB = '" & fechaCobro.ToString("yyyy-MM-dd") & "'"
                        ds = cls.CrearDS(sql)
                        If ds.Tables(0).Rows.Count = 0 Then
                            cantidadHispagos = 0
                        Else
                            cantidadHispagos = Integer.Parse(ds.Tables(0).Rows(0)("CANTIDAD").ToString())
                        End If
                        If cantidadHispagos <= 0 Then

                            sql = "INSERT INTO " & database & "..HISPAGOS (NUMLOTE,NUMRAD,NUMDIAREC,VALAPR,NUMAUTPAG,FECCOB,OBSERV,NUMCOMPAG,FECPAG) " &
                                                                            " VALUES " &
                                                                            " ('" & numRad & "', '" & numRad & "', '" &
                                                                            row("DIAS_RECONOCIDOS").ToString().Trim() & "', '" & row("VALOR_PAGADO").ToString() & "', '" &
                                                                            row("NO_AUTORIZADOR").ToString().Trim() & "', '" & fechaCobro.ToString("yyyy-MM-dd") & "', '" &
                                                                            row("OBSERVACION_EPS_ARL").ToString().Trim() & "', '" & row("RC_NO_COMPROBANTE_PAGO").ToString().Trim() & "', '" &
                                                                            fechaPago.ToString("yyyy-MM-dd") & "')"
                            cls.Ejecutar(sql)

                            sql = " SELECT NUMDIAREC, VALAPR FROM " & database & "..RTAEPS " &
                                                                        " WHERE NUMRAD = '" & numRad & "'"
                            ds = cls.CrearDS(sql)
                            numDiaRecRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("NUMDIAREC").ToString().Trim()) + Integer.Parse(row("DIAS_RECONOCIDOS").ToString().Trim())
                            valaprRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("VALAPR").ToString().Trim()) + Integer.Parse(row("VALOR_PAGADO").ToString())
                            valorReconocidoEps = valaprRtaeps
                            sql = " UPDATE " & database & "..RTAEPS SET " &
                                                                        " NUMDIAREC = '" & row("DIAS_RECONOCIDOS").ToString().Trim() & "', " &
                                                                        " ULTNUMDIAREC = '" & row("DIAS_RECONOCIDOS").ToString().Trim() & "', " &
                                                                        " VALAPR = '" & row("VALOR_PAGADO").ToString() & "', " &
                                                                        " ULTVALAPR = '" & row("VALOR_PAGADO").ToString() & "', " &
                                                                        " NUMAUTPAG = '" & row("NO_AUTORIZADOR").ToString().Trim() & "', " &
                                                                        " FECCOB = '" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                                                                        " OBSERV = '" & row("OBSERVACION_EPS_ARL").ToString().Trim() & "', " &
                                                                        " NUMCOMPAG = '" & row("RC_NO_COMPROBANTE_PAGO").ToString().Trim() & "', " &
                                                                        " FECPAG = '" & fechaPago.ToString("yyyy-MM-dd") & "' " &
                                                                        " WHERE NUMRAD = '" & numRad & "'"
                            cls.Ejecutar(sql)
                            Dim logMessage As String = "Actualización en RTAEPS. " &
                               "NUMRAD=" & numRad & ", " &
                               "NUMDIAREC=" & row("DIAS_RECONOCIDOS").ToString().Trim() & ", " &
                               "VALAPR=" & row("VALOR_PAGADO").ToString() & ", " &
                               "NUMAUTPAG=" & row("NO_AUTORIZADOR").ToString().Trim() & ", " &
                               "FECCOB=" & fechaCobro.ToString("yyyy-MM-dd") & ", " &
                               "OBSERV=" & row("OBSERVACION_EPS_ARL").ToString().Trim() & ", " &
                               "NUMCOMPAG=" & row("RC_NO_COMPROBANTE_PAGO").ToString().Trim() & ", " &
                               "FECPAG=" & fechaPago.ToString("yyyy-MM-dd")
                            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           "VALUES ('" & logMessage & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarRTAEPS')"
                            cls.Ejecutar(logSql)
                            Dim estado = ""
                            If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                                estado = "7"
                            ElseIf valorReconocidoEps < (valorEsperado - variacionCincoPorc) Then
                                estado = "11"
                            End If
                            sql = " UPDATE " & database & "..RADICACIONES SET " &
                                         " ESTADO_INCAPACIDAD = '" & estado & "'" &
                                         " WHERE NO_RADICACION = '" & numeroRadicacion & "' AND " &
                                         " NUMRAD = '" & numRad & "' AND " &
                                         " NUMERO_IDENTIFICACION = '" & row("NUMERO_IDENTIFICACION").ToString().Trim() & "' AND " &
                                         " FECHA_INICIO_INCAPACIDAD = '" & CDate(fechaInicio).ToString("yyyy-MM-dd") & "' AND " &
                                         " FECHA_FIN_INCAPACIDAD = '" & CDate(fechaFin).ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine("estado: " & estado & "sql:" & sql)
                            cls.Ejecutar(sql)
                            Dim logMessagess As String = "Actualización en RADICACIONES. " &
                               "NO_RADICACION=" & numeroRadicacion & ", " &
                               "NUMRAD=" & numRad & ", " &
                               "NUMERO_IDENTIFICACION=" & row("NUMERO_IDENTIFICACION").ToString().Trim() & ", " &
                               "ESTADO_INCAPACIDAD=" & estado & ", " &
                               "FECHA_INICIO_INCAPACIDAD=" & CDate(fechaInicio).ToString("yyyy-MM-dd") & ", " &
                               "FECHA_FIN_INCAPACIDAD=" & CDate(fechaFin).ToString("yyyy-MM-dd")
                            Dim logSqlss As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                           "VALUES ('" & logMessagess & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'ActualizarRADICACIONES')"
                            cls.Ejecutar(logSqlss)
                            If valorEsperado = 0 Or valorEsperado = 1 Then
                                sql = " UPDATE " & database & "..RADICACIONES SET " &
                                    " VALINC = '" & row("VALOR_PAGADO").ToString() & "' " &
                                    " WHERE NO_RADICACION = '" & numeroRadicacion & "' AND " &
                                    " NUMRAD = '" & numRad & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & row("NUMERO_IDENTIFICACION").ToString().Trim() & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & CDate(fechaInicio).ToString("yyyy-MM-dd") & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & CDate(fechaFin).ToString("yyyy-MM-dd") & "'"
                                cls.Ejecutar(sql)
                            End If
                            mdIncap.ActualizarFecRtaeps(numRad)
                            sql = " DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                                " WHERE ID = '" & row("ID").ToString() & "' AND " &
                                " NIT = '" & row("NIT").ToString() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & row("NUMERO_IDENTIFICACION").ToString() & "' AND " &
                                " FECHA_INICIO = '" & fechaInicio.ToString("yyyy-MM-dd") & "' AND " &
                                " FECHA_FIN = '" & fechaFin.ToString("yyyy-MM-dd") & "' AND " &
                                " NO_AUTORIZADOR = '" & row("NO_AUTORIZADOR").ToString() & "' AND " &
                                " FECHA_COBRO = '" & fechaCobro.ToString("yyyy-MM-dd") & "' AND " &
                                " VALOR_PAGADO = '" & row("VALOR_PAGADO").ToString() & "' AND " &
                                " FECHA_PAGO = '" & fechaPago.ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine(sql)
                            ds = cls.CrearDS(sql)
                            resultadoCarg = True

                        Else
                            Debug.WriteLine("La incapacidad ya tiene un pago en los campos: NUMRAD, NUMDIAREC, VALAPR, NUMAUTPAG, FECCOB ")

                        End If
                    ElseIf ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "11" Then
                        valorEsperado = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim())
                        variacionCincoPorc = Integer.Parse(ds.Tables(0).Rows(0)("VALINC").ToString().Trim()) * 0.05
                        sql = " SELECT NUMDIAREC, VALAPR FROM " & database & "..RTAEPS " &
                                                                       " WHERE NUMRAD = '" & numRad & "'"
                        ds = cls.CrearDS(sql)
                        numDiaRecRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("NUMDIAREC").ToString().Trim()) + Integer.Parse(row("DIAS_RECONOCIDOS").ToString().Trim())
                        valaprRtaeps = Integer.Parse(ds.Tables(0).Rows(0)("VALAPR").ToString().Trim()) + Integer.Parse(row("VALOR_PAGADO").ToString())
                        valorReconocidoEps = valaprRtaeps
                        If ds.Tables(0).Rows.Count = 0 Then
                        Else
                            sql = "INSERT INTO " & database & "..HISPAGOS (NUMLOTE,NUMRAD,NUMDIAREC,VALAPR,NUMAUTPAG,FECCOB,OBSERV,NUMCOMPAG,FECPAG) " &
                                                                            " VALUES " &
                                                                            " ('" & numRad & "', '" & numRad & "', '" &
                                                                            row("DIAS_RECONOCIDOS").ToString().Trim() & "', '" & row("VALOR_PAGADO").ToString() & "', '" &
                                                                            row("NO_AUTORIZADOR").ToString().Trim() & "', '" & fechaCobro.ToString("yyyy-MM-dd") & "', '" &
                                                                            row("OBSERVACION_EPS_ARL").ToString().Trim() & "', '" & row("RC_NO_COMPROBANTE_PAGO").ToString().Trim() & "', '" &
                                                                            fechaPago.ToString("yyyy-MM-dd") & "')"
                            cls.Ejecutar(sql)
                            Dim logMessage As String = "Inserción en HISPAGOS. " &
                                                   "NUMLOTE=" & numRad & ", " &
                                                   "NUMRAD=" & numRad & ", " &
                                                   "NUMDIAREC=" & row("DIAS_RECONOCIDOS").ToString().Trim() & ", " &
                                                   "VALAPR=" & row("VALOR_PAGADO").ToString() & ", " &
                                                   "NUMAUTPAG=" & row("NO_AUTORIZADOR").ToString().Trim() & ", " &
                                                   "FECCOB=" & fechaCobro.ToString("yyyy-MM-dd") & ", " &
                                                   "OBSERV=" & row("OBSERVACION_EPS_ARL").ToString().Trim() & ", " &
                                                   "NUMCOMPAG=" & row("RC_NO_COMPROBANTE_PAGO").ToString().Trim() & ", " &
                                                   "FECPAG=" & fechaPago.ToString("yyyy-MM-dd")
                            Dim logSql As String = "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) " &
                                               "VALUES ('" & logMessage & "', (SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), 'INFO', '" & Session("usuario") & "', 'InsertarHISPAGOS')"
                            cls.Ejecutar(logSql)
                            sql = " UPDATE " & database & "..RTAEPS SET " &
                                                                            " NUMDIAREC = '" & numDiaRecRtaeps & "', " &
                                                                            " ULTNUMDIAREC = '" & row("DIAS_RECONOCIDOS").ToString().Trim() & "', " &
                                                                            " VALAPR = '" & valaprRtaeps & "', " &
                                                                            " ULTVALAPR = '" & row("VALOR_PAGADO").ToString() & "', " &
                                                                            " NUMAUTPAG = '" & row("NO_AUTORIZADOR").ToString().Trim() & "', " &
                                                                            " FECCOB = '" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                                                                            " OBSERV = '" & row("OBSERVACION_EPS_ARL").ToString().Trim() & "', " &
                                                                            " NUMCOMPAG = '" & row("RC_NO_COMPROBANTE_PAGO").ToString().Trim() & "', " &
                                                                            " FECPAG = '" & fechaPago.ToString("yyyy-MM-dd") & "' " &
                                                                            " WHERE NUMRAD = '" & numRad & "'"
                            cls.Ejecutar(sql)
                            Dim estado = ""
                            If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                                estado = "7"
                            ElseIf valorReconocidoEps < (valorEsperado - variacionCincoPorc) Then
                                estado = "11"
                            End If
                            sql = " UPDATE " & database & "..RADICACIONES SET " &
                                           " ESTADO_INCAPACIDAD = '" & estado & "'" &
                                           " WHERE NO_RADICACION = '" & numeroRadicacion & "' AND " &
                                           " NUMRAD = '" & numRad & "' AND " &
                                           " NUMERO_IDENTIFICACION = '" & row("NUMERO_IDENTIFICACION").ToString().Trim() & "' AND " &
                                           " FECHA_INICIO_INCAPACIDAD = '" & CDate(fechaInicio).ToString("yyyy-MM-dd") & "' AND " &
                                           " FECHA_FIN_INCAPACIDAD = '" & CDate(fechaFin).ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine("estado: " & estado & "sql:" & sql)
                            cls.Ejecutar(sql)
                            If valorEsperado = 0 Or valorEsperado = 1 Then
                                sql = " UPDATE " & database & "..RADICACIONES SET " &
                                    " VALINC = '" & row("VALOR_PAGADO").ToString() & "' " &
                                    " WHERE NO_RADICACION = '" & numeroRadicacion & "' AND " &
                                    " NUMRAD = '" & numRad & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & row("NUMERO_IDENTIFICACION").ToString().Trim() & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & CDate(fechaInicio).ToString("yyyy-MM-dd") & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & CDate(fechaFin).ToString("yyyy-MM-dd") & "'"
                                cls.Ejecutar(sql)
                            End If
                            mdIncap.ActualizarFecRtaeps(numRad)
                            sql = " DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                                " WHERE ID = '" & row("ID").ToString() & "' AND " &
                                " NIT = '" & row("NIT").ToString() & "' AND " &
                                " NUMERO_IDENTIFICACION = '" & row("NUMERO_IDENTIFICACION").ToString() & "' AND " &
                                " FECHA_INICIO = '" & fechaInicio.ToString("yyyy-MM-dd") & "' AND " &
                                " FECHA_FIN = '" & fechaFin.ToString("yyyy-MM-dd") & "' AND " &
                                " NO_AUTORIZADOR = '" & row("NO_AUTORIZADOR").ToString() & "' AND " &
                                " FECHA_COBRO = '" & fechaCobro.ToString("yyyy-MM-dd") & "' AND " &
                                " VALOR_PAGADO = '" & row("VALOR_PAGADO").ToString() & "' AND " &
                                " FECHA_PAGO = '" & fechaPago.ToString("yyyy-MM-dd") & "'"
                            Debug.WriteLine(sql)
                            ds = cls.CrearDS(sql)
                            resultadoCarg = True
                        End If
                    Else
                        Debug.WriteLine("La incapacidad no esta en estado 2 o 11")
                    End If
                Else
                    Debug.WriteLine("La incapacidad no ha sido ingresada al sistema")
                End If
            Next
            If resultadoCarg Then
                reportarExito("Se cargaron:" & cargados & " pagos que no tienen problemas en el estado de la carga")
            Else
                reportarAdvertencia("No se subio ningún pago debido a su estado de carga")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnActualizar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnActualizar.Click
        vertificarCorrecciones()
        cargarListado()
    End Sub
    Private Sub vertificarCorrecciones()
        Try
            sql = "SELECT * " &
                " FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            For Each row As DataRow In dataTable.Rows
                Dim id As String = row("ID").ToString()
                Dim numRadicacion As String = row("NO_RADICACION").ToString()
                Dim numIdentificacion As String = row("NUMERO_IDENTIFICACION").ToString()
                Dim nit As String = row("NIT").ToString()
                Dim fechaInicio As String = CDate(row("FECHA_INICIO").ToString()).ToString("yyyy-MM-dd")
                Dim fechaFinal As String = CDate(row("FECHA_FIN").ToString()).ToString("yyyy-MM-dd")
                Dim estadoCargaInicial As String = row("ESTADO_CARGA").ToString()
                Dim estadoCarga As String = row("ESTADO_CARGA").ToString()
                If estadoCargaInicial = "Ok" Then
                ElseIf estadoCargaInicial = "LMA SIN VL" Then
                    sql = " SELECT VALINC FROM " & database & "..RADICACIONES " &
                        " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " & " FECHA_INICIO_INCAPACIDAD = '" &
                        fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows(0)("VALINC").ToString() = "0" Or ds.Tables(0).Rows(0)("VALINC").ToString() = "1" Then
                    Else
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Estado no admitido" Then
                    sql = " SELECT ESTADO_INCAPACIDAD FROM " & database & "..RADICACIONES " &
                        " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " & " FECHA_INICIO_INCAPACIDAD = '" &
                        fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "2" Or ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "11" Or ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "12" Then
                        estadoCarga = "Ok"
                    End If
                ElseIf estadoCargaInicial = "Existe en tabla" Then
                    sql = " DELETE FROM " & database & "..PAGOS_RESULTADO_CARGA " &
                        " WHERE ESTADO_CARGA IN ('Existe en tabla') AND " &
                        " USUARIO_CARGA = '" & Session("usuario") & "' AND " &
                        " NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                        " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                        " FECHA_INICIO = '" & fechaInicio & "' AND " &
                        " FECHA_FIN = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)
                ElseIf estadoCargaInicial = "No existe incap" Then
                    sql = " SELECT * FROM " & database & "..RADICACIONES " &
                        " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " & " FECHA_INICIO_INCAPACIDAD = '" &
                        fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count > 0 Then
                        numRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                        estadoCarga = "Ok"
                        sql = "UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                          "NO_RADICACION = '" & numRadicacion.Trim() & "' " &
                          "WHERE  NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                          "FECHA_INICIO = '" & fechaInicio & "' AND " &
                          "FECHA_FIN = '" & fechaFinal & "' AND " &
                          "USUARIO_CARGA = '" & Session("usuario") & "' "
                        cls.Ejecutar(sql)
                    End If
                End If
                If estadoCarga <> estadoCargaInicial Then
                    sql = " UPDATE " & database & "..PAGOS_RESULTADO_CARGA SET " &
                      " ESTADO_CARGA = '" & estadoCarga.Trim() & "'" &
                      " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                      " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                      " FECHA_INICIO = '" & fechaInicio & "' AND " &
                      " FECHA_FIN = '" & fechaFinal & "' "
                    cls.Ejecutar(sql)
                End If
            Next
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