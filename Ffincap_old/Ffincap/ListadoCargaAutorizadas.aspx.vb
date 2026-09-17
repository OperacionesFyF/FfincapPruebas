Imports System.IO
Imports System.Configuration
Imports System.Data

Public Class ListadoCargaAutorizadas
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

            sql = "DELETE FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA " &
                  "WHERE ID = '" & id & "' AND " &
                  "NIT = '" & nit & "' AND " &
                  "USUARIO_CARGA = '" & Session("usuario") & "' "
            cls.Ejecutar(sql)

            cargarListado()
            If identificacion.Trim() <> "" Then
                reportarExito("Se borró correctamente el pago de " & identificacion & " con fecha inicial " & fecInicio)
            Else
                reportarExito("Se borró correctamente el pago.")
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
                  " FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA " &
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

            queryInicio = "SELECT * FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            queryInicioBase = "SELECT * FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "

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
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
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
            Dim id As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0).ToString()
            Dim identificacion As String = filaSeleccionar.Cells(3).Text.Trim()
            Dim estadoCarga As String = filaSeleccionar.Cells(11).Text.Trim()
            Dim nit As String = filaSeleccionar.Cells(1).Text.Trim()
            If estadoCarga <> "Ok" Then Exit Sub
            Dim fechaInicio As DateTime
            Dim fechaFin As DateTime
            Dim fechaCobro As DateTime
            If Not DateTime.TryParse(filaSeleccionar.Cells(4).Text, fechaInicio) Then
                reportarError("No se logró convertir la fecha de inicio: " & filaSeleccionar.Cells(4).Text)
                Exit Sub
            End If
            If Not DateTime.TryParse(filaSeleccionar.Cells(5).Text, fechaFin) Then
                reportarError("No se logró convertir la fecha final: " & filaSeleccionar.Cells(5).Text)
                Exit Sub
            End If
            If Not DateTime.TryParse(filaSeleccionar.Cells(8).Text, fechaCobro) Then
                reportarError("No se logró convertir la fecha de cobro: " & filaSeleccionar.Cells(8).Text)
                Exit Sub
            End If
            Dim numDiasCargue As Integer = Integer.Parse(filaSeleccionar.Cells(6).Text.Trim())
            Dim numAutPag As String = filaSeleccionar.Cells(7).Text.Trim()
            Dim valorPagado As Integer = Integer.Parse(filaSeleccionar.Cells(9).Text.Trim())
            Dim observaciones As String = filaSeleccionar.Cells(10).Text.Trim()
            Dim sqlBusca As String =
                "SELECT TOP (1) NUMRAD, NO_RADICACION, NUMERO_IDENTIFICACION, " &
                "FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, ESTADO_INCAPACIDAD, VALINC " &
                "FROM " & database & "..RADICACIONES " &
                "WHERE NUMERO_IDENTIFICACION = '" & identificacion & "' " &
                "AND FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                "AND FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "' " &
                "AND ESTADO_INCAPACIDAD NOT IN ('8','6') " &
                "AND NIT = '" & nit & "'"
            Dim dsRad As DataSet = cls.CrearDS(sqlBusca
            If dsRad.Tables.Count = 0 OrElse dsRad.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró una radicación activa para este pago.")
                Exit Sub
            End If
            Dim numRad As String = dsRad.Tables(0).Rows(0)("NUMRAD").ToString().Trim()
            Dim numeroRadicacion As String = dsRad.Tables(0).Rows(0)("NO_RADICACION").ToString().Trim()
            Dim estadoIncapacidad As String = dsRad.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString().Trim()
            Dim valorEsperado As Integer = Integer.Parse(dsRad.Tables(0).Rows(0)("VALINC").ToString().Trim())
            If estadoIncapacidad <> "2" AndAlso estadoIncapacidad <> "11" AndAlso estadoIncapacidad <> "12" Then
                reportarAdvertencia("La incapacidad no está en un estado admitido (2, 11 o 12). Estado actual: " & estadoIncapacidad)
                Exit Sub
            End If
            Dim sqlRtaeps As String = "SELECT NUMDIAREC, VALAPR FROM " & database & "..RTAEPS WHERE NUMRAD = '" & numRad & "'"
            Dim dsRtaeps As DataSet = cls.CrearDS(sqlRtaeps)
            If dsRtaeps.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No se encontró registro en RTAEPS para NUMRAD: " & numRad)
                Exit Sub
            End If
            Dim numDiaRecActual As Integer = Integer.Parse(dsRtaeps.Tables(0).Rows(0)("NUMDIAREC").ToString().Trim())
            Dim valAprActual As Integer = Integer.Parse(dsRtaeps.Tables(0).Rows(0)("VALAPR").ToString().Trim())
            Dim numDiaRecRtaeps As Integer = numDiaRecActual + numDiasCargue
            Dim valaprRtaeps As Integer = valAprActual + valorPagado
            Dim valorReconocidoEps As Integer = valaprRtaeps
            Dim sqlUpdRtaeps As String =
                "UPDATE " & database & "..RTAEPS SET " &
                "NUMDIAREC = '" & numDiaRecRtaeps & "', " &
                "ULTNUMDIAREC = '" & numDiasCargue & "', " &
                "VALAPR = '" & valaprRtaeps & "', " &
                "ULTVALAPR = '" & valorPagado & "', " &
                "NUMAUTPAG = '" & numAutPag & "', " &
                "FECCOB = '" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                "OBSERV = '" & observaciones.Replace("'", "''") & "' " &
                "WHERE NUMRAD = '" & numRad & "'"
            cls.Ejecutar(sqlUpdRtaeps)
            Dim variacionCincoPorc As Integer = CInt(valorEsperado * 0.05)
            Dim nuevoEstado As String
            If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                nuevoEstado = "5"
            Else
                nuevoEstado = "10"
            End If
            Dim sqlUpdRad As String =
                "UPDATE " & database & "..RADICACIONES SET " &
                "ESTADO_INCAPACIDAD = '" & nuevoEstado & "' " &
                "WHERE NO_RADICACION = '" & numeroRadicacion & "' " &
                "AND NUMRAD = '" & numRad & "' " &
                "AND NUMERO_IDENTIFICACION = '" & identificacion & "' " &
                "AND FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                "AND FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "'"
            cls.Ejecutar(sqlUpdRad)
            Dim logMessage As String =
                "Procesamiento pago. NO_RADICACION=" & numeroRadicacion &
                ", NUMRAD=" & numRad &
                ", IDENTIFICACION=" & identificacion &
                ", DIAS_CARGADOS=" & numDiasCargue &
                ", VALOR_PAGADO=" & valorPagado &
                ", NUMDIAREC_TOTAL=" & numDiaRecRtaeps &
                ", VALAPR_TOTAL=" & valaprRtaeps &
                ", NUMAUTPAG=" & numAutPag &
                ", FECCOB=" & fechaCobro.ToString("yyyy-MM-dd") &
                ", OBSERV=" & observaciones &
                ", ESTADO_ANTERIOR=" & estadoIncapacidad &
                ", ESTADO_NUEVO=" & nuevoEstado
            Dim logSql As String =
                "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES ('" &
                logMessage.Replace("'", "''") & "', " &
                "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                "'INFO', '" & Session("usuario") & "', 'CARGA PAGOS', '" & numeroRadicacion & "')"
            cls.Ejecutar(logSql)

            mdIncap.ActualizarFecRtaeps(numRad)


            Dim sqlDel As String =
                "DELETE FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA " &
                "WHERE ID = '" & id & "' " &
                "AND NIT = '" & nit & "' " &
                "AND NUMERO_IDENTIFICACION = '" & identificacion & "' " &
                "AND FECHA_INICIO = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                "AND FECHA_FIN = '" & fechaFin.ToString("yyyy-MM-dd") & "' " &
                "AND NO_AUTORIZADOR = '" & numAutPag & "' " &
                "AND FECHA_COBRO = '" & fechaCobro.ToString("yyyy-MM-dd") & "'"
            cls.Ejecutar(sqlDel)

            vertificarCorrecciones()
            cargarListado()
            reportarExito("Se cargaron correctamente los pagos.")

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
            Dim usuario As String = Session("usuario").ToString()

            Dim sqlCarga As String =
                "SELECT * FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA " &
                "WHERE USUARIO_CARGA = '" & usuario & "' AND ESTADO_CARGA = 'Ok'"

            Dim dsCarga As DataSet = cls.CrearDS(sqlCarga)
            Dim dataTable As DataTable = dsCarga.Tables(0)
            Dim cargados As Integer = dataTable.Rows.Count
            Dim resultadoCarg As Boolean = False

            If cargados = 0 Then
                reportarAdvertencia("No hay pagos en estado 'Ok' para procesar.")
                Exit Sub
            End If

            For Each row As DataRow In dataTable.Rows


                Dim fechaInicio As DateTime
                Dim fechaFin As DateTime
                Dim fechaCobro As DateTime

                If Not DateTime.TryParse(row("FECHA_INICIO").ToString(), fechaInicio) Then
                    reportarError("No se logró convertir la fecha de inicio: " & row("FECHA_INICIO"))
                    Continue For
                End If
                If Not DateTime.TryParse(row("FECHA_FIN").ToString(), fechaFin) Then
                    reportarError("No se logró convertir la fecha final: " & row("FECHA_FIN"))
                    Continue For
                End If
                If Not DateTime.TryParse(row("FECHA_COBRO").ToString(), fechaCobro) Then
                    reportarError("No se logró convertir la fecha de cobro: " & row("FECHA_COBRO"))
                    Continue For
                End If

                Dim nit As String = row("NIT").ToString().Trim()
                Dim identificacion As String = row("NUMERO_IDENTIFICACION").ToString().Trim()
                Dim diasReconocidos As Integer = Integer.Parse(row("DIAS_RECONOCIDOS").ToString().Trim())
                Dim valorPagado As Integer = Integer.Parse(row("VALOR_PAGADO").ToString().Trim())
                Dim numAutorizador As String = row("NO_AUTORIZADOR").ToString().Trim()
                Dim observacion As String = row("OBSERVACION_EPS_ARL").ToString().Trim()


                Dim sqlBusca As String =
                    "SELECT TOP (1) NUMRAD, NO_RADICACION, NUMERO_IDENTIFICACION, " &
                    "FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, ESTADO_INCAPACIDAD, VALINC " &
                    "FROM " & database & "..RADICACIONES " &
                    "WHERE NUMERO_IDENTIFICACION = '" & identificacion & "' " &
                    "AND FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                    "AND FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "' " &
                    "AND ESTADO_INCAPACIDAD NOT IN ('8','6') " &
                    "AND NIT = '" & nit & "'"

                Dim dsRad As DataSet = cls.CrearDS(sqlBusca)

                If dsRad.Tables.Count = 0 OrElse dsRad.Tables(0).Rows.Count = 0 Then
                    Debug.WriteLine("La incapacidad no ha sido ingresada al sistema para: " & identificacion)
                    Continue For
                End If

                Dim numRad As String = dsRad.Tables(0).Rows(0)("NUMRAD").ToString().Trim()
                Dim numeroRadicacion As String = dsRad.Tables(0).Rows(0)("NO_RADICACION").ToString().Trim()
                Dim estadoIncapacidad As String = dsRad.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString().Trim()
                Dim valorEsperado As Integer = Integer.Parse(dsRad.Tables(0).Rows(0)("VALINC").ToString().Trim())

                If estadoIncapacidad <> "2" AndAlso estadoIncapacidad <> "11" AndAlso estadoIncapacidad <> "12" Then
                    Debug.WriteLine("La incapacidad no está en estado 2, 11 o 12. Estado actual: " & estadoIncapacidad)
                    Continue For
                End If


                Dim sqlRtaeps As String =
                    "SELECT NUMDIAREC, VALAPR FROM " & database & "..RTAEPS WHERE NUMRAD = '" & numRad & "'"
                Dim dsRtaeps As DataSet = cls.CrearDS(sqlRtaeps)

                If dsRtaeps.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No se encontró registro en RTAEPS para NUMRAD: " & numRad)
                    Continue For
                End If

                Dim numDiaRecActual As Integer = Integer.Parse(dsRtaeps.Tables(0).Rows(0)("NUMDIAREC").ToString().Trim())
                Dim valAprActual As Integer = Integer.Parse(dsRtaeps.Tables(0).Rows(0)("VALAPR").ToString().Trim())

                Dim numDiaRecRtaeps As Integer = numDiaRecActual + diasReconocidos
                Dim valaprRtaeps As Integer = valAprActual + valorPagado
                Dim valorReconocidoEps As Integer = valaprRtaeps

                Dim sqlUpdRtaeps As String =
                    "UPDATE " & database & "..RTAEPS SET " &
                    "NUMDIAREC = '" & numDiaRecRtaeps & "', " &
                    "ULTNUMDIAREC = '" & diasReconocidos & "', " &
                    "VALAPR = '" & valaprRtaeps & "', " &
                    "ULTVALAPR = '" & valorPagado & "', " &
                    "NUMAUTPAG = '" & numAutorizador & "', " &
                    "FECCOB = '" & fechaCobro.ToString("yyyy-MM-dd") & "', " &
                    "OBSERV = '" & observacion.Replace("'", "''") & "' " &
                    "WHERE NUMRAD = '" & numRad & "'"
                cls.Ejecutar(sqlUpdRtaeps)


                Dim variacionCincoPorc As Integer = CInt(valorEsperado * 0.05)
                Dim nuevoEstado As String
                If valorReconocidoEps >= (valorEsperado - variacionCincoPorc) Then
                    nuevoEstado = "5"
                Else
                    nuevoEstado = "10"
                End If
                Dim sqlUpdRad As String =
                    "UPDATE " & database & "..RADICACIONES SET " &
                    "ESTADO_INCAPACIDAD = '" & nuevoEstado & "' " &
                    "WHERE NO_RADICACION = '" & numeroRadicacion & "' " &
                    "AND NUMRAD = '" & numRad & "' " &
                    "AND NUMERO_IDENTIFICACION = '" & identificacion & "' " &
                    "AND FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                    "AND FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "'"
                cls.Ejecutar(sqlUpdRad)

                Dim logMessage As String =
                    "Pago cargado. NO_RADICACION=" & numeroRadicacion &
                    ", NUMRAD=" & numRad &
                    ", IDENTIFICACION=" & identificacion &
                    ", DIAS=" & diasReconocidos &
                    ", VALOR_PAGADO=" & valorPagado &
                    ", NUMDIAREC_TOTAL=" & numDiaRecRtaeps &
                    ", VALAPR_TOTAL=" & valaprRtaeps &
                    ", NUMAUTPAG=" & numAutorizador &
                    ", FECCOB=" & fechaCobro.ToString("yyyy-MM-dd") &
                    ", OBSERV=" & observacion &
                    ", ESTADO_ANTERIOR=" & estadoIncapacidad &
                    ", ESTADO_NUEVO=" & nuevoEstado

                Dim logSql As String =
                    "INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) VALUES ('" &
                    logMessage.Replace("'", "''") & "', " &
                    "(SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time'), " &
                    "'INFO', '" & usuario & "', 'CARGA PAGOS', '" & numeroRadicacion & "')"
                cls.Ejecutar(logSql)

                mdIncap.ActualizarFecRtaeps(numRad)

                Const tablaBorrar As String = "AUTORIZADAS_RESULTADO_CARGA"

                Try
                    Dim sqlDel As String =
                        "DELETE FROM " & database & ".." & tablaBorrar & " " &
                        "WHERE ID = '" & row("ID").ToString() & "' " &
                        "AND NIT = '" & nit & "' " &
                        "AND NUMERO_IDENTIFICACION = '" & identificacion & "' " &
                        "AND FECHA_INICIO = '" & fechaInicio.ToString("yyyy-MM-dd") & "' " &
                        "AND FECHA_FIN = '" & fechaFin.ToString("yyyy-MM-dd") & "' " &
                        "AND NO_AUTORIZADOR = '" & numAutorizador & "' " &
                        "AND FECHA_COBRO = '" & fechaCobro.ToString("yyyy-MM-dd") & "' " &
                        "AND VALOR_PAGADO = '" & valorPagado & "'"
                    cls.Ejecutar(sqlDel)
                Catch exDel As Exception
                    Debug.WriteLine("Error al eliminar ID=" & row("ID").ToString() & ": " & exDel.Message)
                End Try

                resultadoCarg = True
            Next

            vertificarCorrecciones()
            cargarListado()
            If resultadoCarg Then
                reportarExito("Se cargaron " & cargados & " pagos que no tienen problemas en el estado de la carga.")
            Else
                reportarAdvertencia("No se subió ningún pago debido a su estado de carga.")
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
                  " FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA " &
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
                          " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                          " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows.Count > 0 Then
                        If ds.Tables(0).Rows(0)("VALINC").ToString() = "0" OrElse ds.Tables(0).Rows(0)("VALINC").ToString() = "1" Then
                            ' Se mantiene
                        Else
                            estadoCarga = "Ok"
                        End If
                    End If

                ElseIf estadoCargaInicial = "Estado no admitido" Then
                    sql = " SELECT ESTADO_INCAPACIDAD FROM " & database & "..RADICACIONES " &
                          " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                          " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND NO_RADICACION = '" & numRadicacion & "'"
                    ds = cls.CrearDS(sql)

                    If ds.Tables(0).Rows.Count > 0 Then
                        If ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "2" OrElse ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "11" OrElse ds.Tables(0).Rows(0)("ESTADO_INCAPACIDAD").ToString() = "12" Then
                            estadoCarga = "Ok"
                        End If
                    End If

                ElseIf estadoCargaInicial = "Existe en tabla" Then
                    sql = " DELETE FROM " & database & "..AUTORIZADAS_RESULTADO_CARGA " &
                          " WHERE ESTADO_CARGA IN ('Existe en tabla') AND " &
                          " USUARIO_CARGA = '" & Session("usuario") & "' AND " &
                          " NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                          " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                          " FECHA_INICIO = '" & fechaInicio & "' AND " &
                          " FECHA_FIN = '" & fechaFinal & "' "
                    cls.Ejecutar(sql)

                ElseIf estadoCargaInicial = "No existe incap" Then
                    sql = " SELECT * FROM " & database & "..RADICACIONES " &
                          " WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion & "' AND NIT = '" & nit & "' AND " &
                          " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' "
                    ds = cls.CrearDS(sql)
                    If ds.Tables(0).Rows.Count > 0 Then
                        numRadicacion = ds.Tables(0).Rows(0)("NO_RADICACION").ToString()
                        estadoCarga = "Ok"
                        sql = "UPDATE " & database & "..AUTORIZADAS_RESULTADO_CARGA SET " &
                              "NO_RADICACION = '" & numRadicacion.Trim() & "' " &
                              "WHERE  NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                              "FECHA_INICIO = '" & fechaInicio & "' AND " &
                              "FECHA_FIN = '" & fechaFinal & "' AND " &
                              "USUARIO_CARGA = '" & Session("usuario") & "' "
                        cls.Ejecutar(sql)
                    End If
                End If

                If estadoCarga <> estadoCargaInicial Then
                    sql = " UPDATE " & database & "..AUTORIZADAS_RESULTADO_CARGA SET " &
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