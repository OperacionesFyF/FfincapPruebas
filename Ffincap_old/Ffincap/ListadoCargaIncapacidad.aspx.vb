Imports System.Data.SqlClient

Public Class ListadoCargaIncapacidad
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
                ' === CARGAS ===
                Case "CARGA_INCAP" : columna = "CANT_CARGA_INCAP"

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
                Case "ESTADO_12" : columna = "CANT_ESTADO_12"
                Case "ESTADO_14" : columna = "CANT_ESTADO_14"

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
        End Try
    End Sub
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
    Protected Sub imgbttCrearUsuario_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(8).Text
            If estadoCarga = "Empleado no existe" Then
                Dim cc As String = filaSeleccionar.Cells(3).Text
                Session("cc") = cc
                Session("nit") = filaSeleccionar.Cells(2).Text
                Response.Redirect("~/RegistrarEmpleados.aspx?cargaIncap=DesdeCarga", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCrearDiagnostico_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(8).Text
            If estadoCarga = "Diagnostico no existe" Then
                Session("numeroRadicado") = filaSeleccionar.Cells(1).Text
                Response.Redirect("~/RegistrarAjusteDiagnostico.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttCrearAusencia_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(8).Text
            Session("estadoCarga") = estadoCarga
            Session("numRadicado") = filaSeleccionar.Cells(1).Text
            Session("numIdent") = filaSeleccionar.Cells(3).Text
            If estadoCarga = "origenIncon" Or estadoCarga = "contingenciaIncon" Or estadoCarga = "atencionIncon" Or estadoCarga = "tramiteIncon" Then
                Response.Redirect("~/RegistrarTipoAusencia.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttCargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim resultadoCarg As Boolean = False
            Dim lbttEditar As ImageButton = CType(sender, ImageButton)
            Dim filaSeleccionar As GridViewRow = CType(lbttEditar.NamingContainer, GridViewRow)
            Dim estadoCarga As String = filaSeleccionar.Cells(8).Text
            Dim numRadicacion As String = filaSeleccionar.Cells(1).Text
            Dim nitSelectGrilla As String = filaSeleccionar.Cells(2).Text
            Dim numIdenti As String = filaSeleccionar.Cells(3).Text
            If estadoCarga <> "Ok" Then Exit Sub
            sql = $"SELECT * FROM {database}..RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION='{numRadicacion}' AND NIT='{nitSelectGrilla}' AND USUARIO_CARGA='{Session("usuario")}'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then Exit Sub
            Dim row As DataRow = ds.Tables(0).Rows(0)
            Dim fechaRecepcion, fechaInicio, fechaFin, fechaEmpresa, fechaCausacion, fechaFinProrroga As DateTime
            If Not DateTime.TryParse(row("FECHA_RECEPCION").ToString(), fechaRecepcion) Then reportarError("Error en FECHA_RECEPCION")
            If Not DateTime.TryParse(row("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicio) Then reportarError("Error en FECHA_INICIO_INCAPACIDAD")
            If Not DateTime.TryParse(row("FECHA_FIN_INCAPACIDAD").ToString(), fechaFin) Then reportarError("Error en FECHA_FIN_INCAPACIDAD")
            If Not DateTime.TryParse(row("FECRECEMP").ToString(), fechaEmpresa) Then reportarError("Error en FECRECEMP")
            If Not DateTime.TryParse(row("FECCAU").ToString(), fechaCausacion) Then reportarError("Error en FECCAU")
            Dim prorroga As String = "N"
            sql = $"SELECT TOP 1 FECHA_FIN_INCAPACIDAD FROM {database}..RADICACIONES WHERE NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}' AND NIT='{row("NIT")}' AND DIAGNOSTICO='{row("DIAGNOSTICO")}' ORDER BY FECHA_FIN_INCAPACIDAD DESC"
            dsDos = cls.CrearDS(sql)
            If dsDos.Tables(0).Rows.Count > 0 AndAlso DateTime.TryParse(dsDos.Tables(0).Rows(0)("FECHA_FIN_INCAPACIDAD").ToString(), fechaFinProrroga) Then
                Dim diferenciaDias = (fechaInicio - fechaFinProrroga).Days
                If diferenciaDias > 0 AndAlso diferenciaDias + 1 <= 30 Then
                    prorroga = "S"
                End If
            End If
            sql = $"INSERT INTO {database}..RADICACIONES (NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECHA_RECEPCION,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,DIAGNOSTICO,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE,TOTAL_DOCUMENTOS_ENTREGADOS,ESTADO_INCAPACIDAD,FECRECEMP,PRORGA,OBSERV,TXTMEDNUMIDE,TXTMEDNOM,TXTMEDRM,TXTMEDTELCTO,TXTNUMINCEPS,TIPLOT,CAUDEV,FLGREL,FECCAU,VALINC) VALUES (" &
              $"'{row("NO_RADICACION")}', '{row("NIT")}', '{row("NUMERO_IDENTIFICACION")}', '{fechaRecepcion:yyyy/MM/dd}', '{fechaInicio:yyyy/MM/dd}', '{fechaFin:yyyy/MM/dd}', '{row("DIAS_INCAPACIDAD")}', '{row("DIAGNOSTICO")}', '{row("ORIGEN_ENFERMEDAD")}', '{row("TIPO_CONTINGENCIA")}', '{row("TIPO_ATENCION")}', '{row("TRAMITE")}', '{row("TOTAL_DOCUMENTOS_ENTREGADOS")}', '1', '{fechaEmpresa:yyyy/MM/dd}', '{prorroga}', '{row("OBSERV")}', '{row("TXTMEDNUMIDE")}', '{row("TXTMEDNOM")}', '{row("TXTMEDRM")}', '{row("TXTMEDTELCTO")}', '{row("TXTNUMINCEPS")}', '0', '0', '{row("FLGREL")}', '{fechaCausacion:yyyy/MM/dd}', '{row("VALINC")}' )"
            cls.CrearDS(sql)
            RegistrarAccionUsuario("REGISTRO_NUEVO")
            sql = $"SELECT TOP 1 NUMRAD FROM {database}..RADICACIONES WHERE NO_RADICACION='{row("NO_RADICACION")}' AND NIT='{row("NIT")}' AND NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}' AND FECHA_INICIO_INCAPACIDAD='{fechaInicio:yyyy/MM/dd}' AND FECHA_FIN_INCAPACIDAD='{fechaFin:yyyy/MM/dd}' ORDER BY FECHA_FIN_INCAPACIDAD DESC"
            dsDos = cls.CrearDS(sql)
            Dim numRad As String = dsDos.Tables(0).Rows(0)("NUMRAD").ToString()
            sql = $"INSERT INTO {database}..RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION,DOCUMENTO_ANEXO) VALUES ('{numRad}', '{row("TOTAL_DOCUMENTOS_ENTREGADOS")}')"
            cls.Ejecutar(sql)
            creaRtaEps(numRad, row("NO_RADICACION"), row("NUMERO_IDENTIFICACION"), row("DIAGNOSTICO"), fechaInicio, fechaFin, row("DIAS_INCAPACIDAD"))
            mdIncap.ActualizarFecRtaeps(numRad)
            sql = $"DELETE FROM {database}..RADICACIONES_RESULTADO_CARGA WHERE NO_RADICACION='{numRadicacion}' AND NUMERO_IDENTIFICACION='{row("NUMERO_IDENTIFICACION")}' AND FECHA_INICIO_INCAPACIDAD='{fechaInicio:yyyy-MM-dd}' AND FECHA_FIN_INCAPACIDAD='{fechaFin:yyyy-MM-dd}' AND ESTADO_CARGA='Ok' AND DIAGNOSTICO='{row("DIAGNOSTICO")}'"
            cls.CrearDS(sql)
            sql = $"SELECT * FROM {database}..RADICACIONES_RESULTADO_CARGA WHERE USUARIO_CARGA='{Session("usuario")}'"
            ds = cls.CrearDS(sql)
            grdConfi.DataSource = If(ds.Tables(0).Rows.Count > 0, ds, Nothing)
            grdConfi.DataBind()
            btnCargar.Visible = (ds.Tables(0).Rows.Count > 0)
            resultadoCarg = True
            If resultadoCarg Then
                reportarExito($"Se cargó correctamente la incapacidad: {numRadicacion}")
            End If
        Catch ex As Exception
            reportarError("Error inesperado: " & ex.Message)
        End Try
    End Sub

    Protected Sub imgbttCrearFechas_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(8).Text
            Session("id") = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Session("noRadicado") = filaSeleccionar.Cells(1).Text
            If estadoCarga = "Dias incorrectos" Then
                Response.Redirect("~/RegistrarCorrecFechas.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttValidaPosibleExiste_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim estadoCarga As String = filaSeleccionar.Cells(8).Text
            If estadoCarga = "Posible existe" Then
                Session("id") = filaSeleccionar.Cells(1).Text
                Session("cc") = filaSeleccionar.Cells(3).Text
                Session("fecIni") = filaSeleccionar.Cells(5).Text
                Session("diasInc") = filaSeleccionar.Cells(7).Text
                Session("diagnos") = filaSeleccionar.Cells(4).Text
                Response.Redirect("~/RegistrarValPosibleExiste.aspx", False)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            sql = "SELECT * " &
                " FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                Me.btnCargar.Visible = False
                reportarAdvertencia("No existen incapacidades cargadas de su parte.")
            End If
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
            queryInicio = "SELECT * FROM " & database & "..RADICACIONES_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            queryInicioBase = "SELECT * FROM " & database & "..RADICACIONES_RESULTADO_CARGA WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_INICIO_INCAPACIDAD = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_RECEPCION = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If
            If Me.txtBusEstado.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " ESTADO_CARGA = '" & Me.txtBusEstado.Text.Trim() & "' "
            End If
            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            Else
                ds = cls.CrearDS(queryInicioBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            Dim resultadoCarg As Boolean = False
            Dim resulDatosVacios As Boolean = False
            Dim estadoCarga As String
            Dim numRadicacion As String
            Dim nitSelectGrilla As String
            sql = "SELECT * " &
                "FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                "WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            For Each row As DataRow In dataTable.Rows
                If String.IsNullOrEmpty(row("NO_RADICACION").ToString()) Or String.IsNullOrEmpty(row("NIT").ToString()) Or String.IsNullOrEmpty(row("NUMERO_IDENTIFICACION").ToString()) Or String.IsNullOrEmpty(row("FECRECEMP").ToString()) Or String.IsNullOrEmpty(row("FECHA_RECEPCION").ToString()) Or String.IsNullOrEmpty(row("FECHA_INICIO_INCAPACIDAD").ToString()) Or String.IsNullOrEmpty(row("FECHA_FIN_INCAPACIDAD").ToString()) Or String.IsNullOrEmpty(row("DIAS_INCAPACIDAD").ToString()) Or String.IsNullOrEmpty(row("DIAGNOSTICO").ToString()) Or String.IsNullOrEmpty(row("ORIGEN_ENFERMEDAD").ToString()) Or String.IsNullOrEmpty(row("TIPO_CONTINGENCIA").ToString()) Or String.IsNullOrEmpty(row("TIPO_ATENCION").ToString()) Or String.IsNullOrEmpty(row("TRAMITE").ToString()) Or String.IsNullOrEmpty(row("DOCUMENTO_ANEXO").ToString()) Or String.IsNullOrEmpty(row("TOTAL_DOCUMENTOS_ENTREGADOS").ToString()) Or String.IsNullOrEmpty(row("PRORGA").ToString()) Or String.IsNullOrEmpty(row("FLGREL").ToString()) Or String.IsNullOrEmpty(row("FECCAU").ToString()) Or String.IsNullOrEmpty(row("VALINC").ToString()) Or String.IsNullOrEmpty(row("ESTADO_CARGA").ToString()) Then
                    Debug.WriteLine("ingreso donde falta algún dato = " & String.IsNullOrEmpty(row("NO_RADICACION").ToString()))
                Else
                    estadoCarga = row("ESTADO_CARGA").ToString()
                    numRadicacion = row("NO_RADICACION").ToString()
                    nitSelectGrilla = row("NIT").ToString()
                    If estadoCarga = "Ok" Then
                        sql = "SELECT * FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                            " WHERE NO_RADICACION ='" & numRadicacion & "' AND " &
                            " NIT = '" & nitSelectGrilla & "' AND " &
                            " USUARIO_CARGA = '" & Session("usuario") & "' "
                        ds = cls.CrearDS(sql)
                        Dim prorroga As String
                        Dim fechaRecepcion As DateTime
                        Dim fechaInicio As DateTime
                        Dim fechaFin As DateTime
                        Dim fechaEmpresa As DateTime
                        Dim fechaCausacion As DateTime
                        Dim fechaFinProrroga As DateTime
                        Dim diferenciaDias As Integer = 0
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECHA_RECEPCION"), fechaRecepcion) Then
                        Else
                            reportarError("No se logró convertir la fecha de recepción: " & ds.Tables(0).Rows(0).Item("FECHA_RECEPCION"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD"), fechaInicio) Then
                        Else
                            reportarError("No se logró convertir la fecha de inicio: " & ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"), fechaFin) Then
                        Else
                            reportarError("No se logró convertir la fecha final: " & ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECRECEMP"), fechaEmpresa) Then
                        Else
                            reportarError("No se logró convertir la fecha de empresa: " & ds.Tables(0).Rows(0).Item("FECRECEMP"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECCAU"), fechaCausacion) Then
                        Else
                            reportarError("No se logró convertir la fecha de causación " & ds.Tables(0).Rows(0).Item("FECCAU"))
                        End If
                        sql = " SELECT TOP 1 FECHA_FIN_INCAPACIDAD FROM " & database & "..RADICACIONES " &
                                " WHERE NUMERO_IDENTIFICACION = '" & ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION").ToString & "' AND " &
                                " NIT = '" & ds.Tables(0).Rows(0).Item("NIT").ToString & "' AND " &
                                " DIAGNOSTICO = '" & ds.Tables(0).Rows(0).Item("DIAGNOSTICO").ToString &
                                "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                        dsDos = cls.CrearDS(sql)
                        If dsDos.Tables(0).Rows.Count > 0 Then
                            If DateTime.TryParse(dsDos.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"), fechaFinProrroga) Then
                            Else
                                reportarError("No se logró convertir la fecha final de la prorroga: " & dsDos.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
                            End If
                            If fechaInicio >= fechaFinProrroga Then
                                diferenciaDias = (fechaInicio - fechaFinProrroga).Days
                                If diferenciaDias >= 0 And (diferenciaDias + 1) <= 31 Then
                                    prorroga = "S"
                                Else
                                    prorroga = "N"
                                End If
                            Else
                                prorroga = "N"
                            End If
                        Else
                            prorroga = "N"
                        End If
                        sql = "INSERT INTO " & database & "..RADICACIONES (NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECHA_RECEPCION,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,DIAGNOSTICO,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE,TOTAL_DOCUMENTOS_ENTREGADOS,ESTADO_INCAPACIDAD,FECRECEMP,PRORGA,OBSERV,TXTMEDNUMIDE,TXTMEDNOM,TXTMEDRM,TXTMEDTELCTO,TXTNUMINCEPS,TIPLOT,CAUDEV,FLGREL,FECCAU,VALINC) " &
                        " VALUES " &
                        " ('" & ds.Tables(0).Rows(0).Item("NO_RADICACION").ToString & "', '" & ds.Tables(0).Rows(0).Item("NIT").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION").ToString & "', '" & fechaRecepcion.ToString("yyyy/MM/dd") & "', 
                        '" & fechaInicio.ToString("yyyy/MM/dd") & "', '" & fechaFin.ToString("yyyy/MM/dd") & "', 
                        '" & ds.Tables(0).Rows(0).Item("DIAS_INCAPACIDAD").ToString & "', '" & ds.Tables(0).Rows(0).Item("DIAGNOSTICO").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("ORIGEN_ENFERMEDAD").ToString & "', '" & ds.Tables(0).Rows(0).Item("TIPO_CONTINGENCIA").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TIPO_ATENCION").ToString & "', '" & ds.Tables(0).Rows(0).Item("TRAMITE").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TOTAL_DOCUMENTOS_ENTREGADOS").ToString & "', '1', '" & fechaEmpresa.ToString("yyyy/MM/dd") & "', 
                        '" & prorroga & "', '" & ds.Tables(0).Rows(0).Item("OBSERV").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TXTMEDNUMIDE").ToString & "', '" & ds.Tables(0).Rows(0).Item("TXTMEDNOM").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TXTMEDRM").ToString & "', '" & ds.Tables(0).Rows(0).Item("TXTMEDTELCTO").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TXTNUMINCEPS") & "', '0', '0', '" & ds.Tables(0).Rows(0).Item("FLGREL").ToString & "', '" & fechaCausacion.ToString("yyyy/MM/dd") & "', 
                        '" & ds.Tables(0).Rows(0).Item("VALINC").ToString & "')"
                        cls.Ejecutar(sql)
                        RegistrarAccionUsuario("REGISTRO_NUEVO")
                        sql = " SELECT TOP 1 NUMRAD FROM " & database & "..RADICACIONES " &
                                    " WHERE NO_RADICACION = '" & ds.Tables(0).Rows(0).Item("NO_RADICACION").ToString() & "' AND " &
                                    " NIT = '" & ds.Tables(0).Rows(0).Item("NIT").ToString() & "' AND " &
                                    " NUMERO_IDENTIFICACION = '" & ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION").ToString() & "' AND " &
                                    " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy/MM/dd") & "' AND " &
                                    " FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy/MM/dd") & "' ORDER BY FECHA_FIN_INCAPACIDAD DESC "
                        dsDos = cls.CrearDS(sql)
                        sql = "INSERT INTO " & database & "..RADICACIONES_DOCUMENTOS_ANEXOS (NO_RADICACION,DOCUMENTO_ANEXO) " &
                            " VALUES " &
                            " ('" & dsDos.Tables(0).Rows(0)("NUMRAD").ToString() & "', '" & ds.Tables(0).Rows(0).Item("TOTAL_DOCUMENTOS_ENTREGADOS").ToString & "')"
                        Debug.WriteLine(sql)
                        cls.Ejecutar(sql)
                        creaRtaEps(dsDos.Tables(0).Rows(0).Item("NUMRAD"), ds.Tables(0).Rows(0).Item("NO_RADICACION"),
                                   ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION"), ds.Tables(0).Rows(0).Item("DIAGNOSTICO"),
                                   fechaInicio, fechaFin, ds.Tables(0).Rows(0).Item("DIAS_INCAPACIDAD"))
                        mdIncap.ActualizarFecRtaeps(dsDos.Tables(0).Rows(0).Item("NUMRAD"))
                        sql = "DELETE FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                            " WHERE NO_RADICACION = '" & numRadicacion & "' AND " &
                            " NUMERO_IDENTIFICACION = '" & ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION").ToString & "' AND " &
                            " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio.ToString("yyyy-MM-dd") & "' AND " &
                            " FECHA_FIN_INCAPACIDAD = '" & fechaFin.ToString("yyyy-MM-dd") & "' AND " &
                            " ESTADO_CARGA = 'Ok' AND " &
                            " DIAGNOSTICO = '" & ds.Tables(0).Rows(0).Item("DIAGNOSTICO").ToString & "'"
                        cls.CrearDS(sql)
                        resultadoCarg = True
                    ElseIf estadoCarga = "Ya fue ingresada" Or estadoCarga = "Existe en tabla" Then
                        sql = "SELECT TOP 1 * FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                            " WHERE NO_RADICACION ='" & numRadicacion & "' AND " &
                            " NIT = '" & nitSelectGrilla & "' AND " &
                            " ESTADO_CARGA IN ('Ya fue ingresada','Existe en tabla') AND " &
                            " USUARIO_CARGA = '" & Session("usuario") & "' "
                        ds = cls.CrearDS(sql)
                        Dim idRegisTempo As String = ds.Tables(0).Rows(0).Item("ID").ToString()
                        Dim fechaRecepcion As DateTime
                        Dim fechaInicio As DateTime
                        Dim fechaFin As DateTime
                        Dim fechaEmpresa As DateTime
                        Dim fechaCausacion As DateTime
                        Dim fechaUsuarioIngreso As DateTime
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECHA_RECEPCION").ToString(), fechaRecepcion) Then
                        Else
                            reportarError("No se logró convertir la fecha de recepción: " & ds.Tables(0).Rows(0).Item("FECHA_RECEPCION"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicio) Then
                        Else
                            reportarError("No se logró convertir la fecha de inicio: " & ds.Tables(0).Rows(0).Item("FECHA_INICIO_INCAPACIDAD"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD").ToString(), fechaFin) Then
                        Else
                            reportarError("No se logró convertir la fecha final: " & ds.Tables(0).Rows(0).Item("FECHA_FIN_INCAPACIDAD"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECRECEMP").ToString(), fechaEmpresa) Then
                        Else
                            reportarError("No se logró convertir la fecha de empresa: " & ds.Tables(0).Rows(0).Item("FECRECEMP"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECCAU").ToString(), fechaCausacion) Then
                        Else
                            reportarError("No se logró convertir la fecha de causación " & ds.Tables(0).Rows(0).Item("FECCAU"))
                        End If
                        If DateTime.TryParse(ds.Tables(0).Rows(0).Item("FECUSUARIOCARGA").ToString(), fechaUsuarioIngreso) Then
                        Else
                            reportarError("No se logró convertir la fecha del usuario que ingreso el dato " & ds.Tables(0).Rows(0).Item("FECUSUARIOCARGA"))
                        End If
                        sql = "INSERT INTO " & database & "..RADICACIONES_REPETIDAS (NO_RADICACION,NIT,NUMERO_IDENTIFICACION,FECHA_RECEPCION,FECHA_INICIO_INCAPACIDAD,FECHA_FIN_INCAPACIDAD,DIAS_INCAPACIDAD,DIAGNOSTICO,ORIGEN_ENFERMEDAD,TIPO_CONTINGENCIA,TIPO_ATENCION,TRAMITE,TOTAL_DOCUMENTOS_ENTREGADOS,ESTADO_INCAPACIDAD,FECRECEMP,PRORGA,OBSERV,TXTMEDNUMIDE,TXTMEDNOM,TXTMEDRM,TXTMEDTELCTO,TXTNUMINCEPS,TIPLOT,CAUDEV,FLGREL,FECCAU,VALINC,ESTADO_VALIDA,FECUSUARIOINGRESO,USUARIO_INGRESO) " &
                        " VALUES " &
                        " ('" & ds.Tables(0).Rows(0).Item("NO_RADICACION").ToString & "', '" & ds.Tables(0).Rows(0).Item("NIT").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION").ToString & "', '" & fechaRecepcion.ToString("yyyy/MM/dd") & "', 
                        '" & fechaInicio.ToString("yyyy/MM/dd") & "', '" & fechaFin.ToString("yyyy/MM/dd") & "', 
                        '" & ds.Tables(0).Rows(0).Item("DIAS_INCAPACIDAD").ToString & "', '" & ds.Tables(0).Rows(0).Item("DIAGNOSTICO").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("ORIGEN_ENFERMEDAD").ToString & "', '" & ds.Tables(0).Rows(0).Item("TIPO_CONTINGENCIA").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TIPO_ATENCION").ToString & "', '" & ds.Tables(0).Rows(0).Item("TRAMITE").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TOTAL_DOCUMENTOS_ENTREGADOS").ToString & "', '0', '" & fechaEmpresa.ToString("yyyy/MM/dd") & "', 
                        'N', '" & ds.Tables(0).Rows(0).Item("OBSERV").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TXTMEDNUMIDE").ToString & "', '" & ds.Tables(0).Rows(0).Item("TXTMEDNOM").ToString & "', 
                        '" & ds.Tables(0).Rows(0).Item("TXTMEDRM").ToString & "', '" & ds.Tables(0).Rows(0).Item("TXTMEDTELCTO").ToString & "', 
                        '', '0', '0', '" & ds.Tables(0).Rows(0).Item("FLGREL").ToString & "', '" & fechaCausacion.ToString("yyyy/MM/dd") & "', 
                        '" & ds.Tables(0).Rows(0).Item("VALINC").ToString & "', '0', '" & fechaUsuarioIngreso.ToString("yyyy/MM/dd") & "', '" &
                        ds.Tables(0).Rows(0).Item("USUARIO_CARGA").ToString & "')"
                        cls.Ejecutar(sql)
                        sql = "DELETE  FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                            " WHERE NO_RADICACION = '" & numRadicacion & "' AND " &
                            " ID = '" & idRegisTempo & "' AND " &
                            " NUMERO_IDENTIFICACION = '" & ds.Tables(0).Rows(0).Item("NUMERO_IDENTIFICACION").ToString & "' AND " &
                            " USUARIO_CARGA = '" & ds.Tables(0).Rows(0).Item("USUARIO_CARGA").ToString & "' AND " &
                            " ESTADO_CARGA IN ('Ya fue ingresada','Existe en tabla') " &
                            " "
                        cls.CrearDS(sql)
                        ds = cls.CrearDS(sql)
                        resultadoCarg = True
                    End If
                    resulDatosVacios = True
                End If
            Next
            sql = "SELECT * " &
                " FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                Me.btnCargar.Visible = False
                grdConfi.DataSource = Nothing
                grdConfi.DataBind()
            Else
                Me.btnCargar.Visible = True
                grdConfi.DataSource = ds
                grdConfi.DataBind()
            End If
            If resultadoCarg Then
                reportarExito("Se cargaron correctamente las incapacidades que no estaban registradas")
            Else
                If resulDatosVacios Then
                    reportarAdvertencia("No se subio ninguna incapacidad debido a su estado de carga")
                Else
                    reportarAdvertencia("No se subio alguna incapacidad porque tiene algun campo vacio")
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub creaRtaEps(ByVal numeroRad As String, ByVal noRadicacion As String, ByVal numeroIdentificacion As String, ByVal diagnostico As String, ByVal fecIniNueva As DateTime, ByVal fecFinNueva As DateTime, ByVal diasIncapNueva As String)
        Try
            sql = "INSERT INTO " & database & "..RTAEPS (NUMLOTE,NUMRAD,NUMDIAREC,ULTNUMDIAREC,FECCOB,FECPAG) " &
              " VALUES " &
              " ('" & numeroRad & "', '" & numeroRad & "', '0', '0', NULL, NULL)"
            cls.Ejecutar(sql)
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
                " FROM " & database & "..RADICACIONES_RESULTADO_CARGA " &
                " WHERE USUARIO_CARGA = '" & Session("usuario") & "' "
            ds = cls.CrearDS(sql)
            Dim dataTable As DataTable = ds.Tables(0)
            For Each row As DataRow In dataTable.Rows
                Dim numRadicacion As String = row("NO_RADICACION").ToString()
                Dim numIdentificacion As String = row("NUMERO_IDENTIFICACION").ToString()
                Dim nitSelec As String = row("NIT").ToString()
                Dim diagnostico As String = row("DIAGNOSTICO").ToString()
                Dim fechaInicio As String = CDate(row("FECHA_INICIO_INCAPACIDAD").ToString()).ToString("yyyy-MM-dd")
                Dim fechaFinal As String = CDate(row("FECHA_FIN_INCAPACIDAD").ToString()).ToString("yyyy-MM-dd")
                Dim diasIncap As String = row("DIAS_INCAPACIDAD").ToString()
                Dim estadoCarga As String = row("ESTADO_CARGA").ToString()
                Dim estadoCargaInicial As String = row("ESTADO_CARGA").ToString()
                Dim resultadoTemporal As String
                Dim origenEnfermedad As String = row("ORIGEN_ENFERMEDAD").ToString()
                Dim tipoContingencia As String = row("TIPO_CONTINGENCIA").ToString()
                Dim tipoAtencion As String = row("TIPO_ATENCION").ToString()
                Dim tipoTramite As String = row("TRAMITE").ToString()
                Dim resultadoTramite As String = ""
                Dim resulValidTotal As Object
                If estadoCarga = "Ok" Then
                ElseIf estadoCarga = "Empleado no existe" Then
                    sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO " &
                        "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                        "NIT_EMPRESA = '" & nitSelec.Trim() & "'"
                    ds = cls.CrearDS(sql)
                    resultadoTemporal = ds.Tables(0).Rows(0)("CANTIDAD").ToString()
                    If resultadoTemporal > 0 Then
                        resulValidTotal = vertificarCorreccionesTotales(numRadicacion, numIdentificacion, nitSelec, diagnostico,
                                                                        fechaInicio, fechaFinal, diasIncap, estadoCarga,
                                                                        estadoCargaInicial, origenEnfermedad,
                                                                        tipoContingencia, tipoAtencion, tipoTramite)
                        If resulValidTotal(0) <> "" Then
                            sql = " UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
                              " ESTADO_CARGA = '" & resulValidTotal(0) & "' " &
                              " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                              " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                              " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND " &
                              " FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND ESTADO_CARGA = 'Empleado no existe'"
                            cls.Ejecutar(sql)
                        End If
                    End If
                ElseIf estadoCarga = "Diagnostico no existe" Then
                    sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..DIAGNOSTICOS" &
                        " WHERE DIAGNOSTICO = '" & diagnostico.Trim() & "'"
                    ds = cls.CrearDS(sql)
                    resultadoTemporal = ds.Tables(0).Rows(0)("CANTIDAD").ToString()
                    If resultadoTemporal > 0 Then
                        resulValidTotal = vertificarCorreccionesTotales(numRadicacion, numIdentificacion, nitSelec, diagnostico,
                                                                        fechaInicio, fechaFinal, diasIncap, estadoCarga,
                                                                        estadoCargaInicial, origenEnfermedad,
                                                                        tipoContingencia, tipoAtencion, tipoTramite)
                        If resulValidTotal(0) <> "" Then
                            sql = " UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
                              " ESTADO_CARGA = '" & resulValidTotal(0) & "' " &
                              " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                              " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                              " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND " &
                              " FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND ESTADO_CARGA = 'Diagnostico no existe'"
                            cls.Ejecutar(sql)
                        End If
                    End If
                ElseIf estadoCarga = "Dias incorrectos" Then
                    Dim fechaInicioValid As Date = CDate(row("FECHA_INICIO_INCAPACIDAD").ToString())
                    Dim fechaFinalValid As Date = CDate(row("FECHA_FIN_INCAPACIDAD").ToString())
                    Dim diferencia As TimeSpan = fechaFinalValid - fechaInicioValid
                    Dim diferenciaEnDias As Integer = diferencia.Days + 1
                    If diferenciaEnDias = diasIncap Then
                        resulValidTotal = vertificarCorreccionesTotales(numRadicacion, numIdentificacion, nitSelec, diagnostico,
                                                                        fechaInicio, fechaFinal, diasIncap, estadoCarga,
                                                                        estadoCargaInicial, origenEnfermedad,
                                                                        tipoContingencia, tipoAtencion, tipoTramite)
                        If resulValidTotal(0) <> "" Then
                            sql = " UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
                          " ESTADO_CARGA = '" & resulValidTotal(0) & "' " &
                          " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                          " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                          " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND " &
                          " FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND ESTADO_CARGA = '" &
                          estadoCargaInicial & "'"
                            cls.Ejecutar(sql)
                        End If
                    End If
                ElseIf estadoCarga = "origenIncon" Or estadoCarga = "contingenciaIncon" Or estadoCarga = "atencionIncon" Or estadoCarga = "tramiteIncon" Then
                    resulValidTotal = vertificarCorreccionesTotales(numRadicacion, numIdentificacion, nitSelec, diagnostico,
                                                                        fechaInicio, fechaFinal, diasIncap, estadoCarga,
                                                                        estadoCargaInicial, origenEnfermedad,
                                                                        tipoContingencia, tipoAtencion, tipoTramite)
                    If resulValidTotal(0) <> "" Then
                        sql = " UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET " &
                            " ESTADO_CARGA = '" & resulValidTotal(0) & "'" &
                            " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND " &
                            " NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                            " FECHA_INICIO_INCAPACIDAD = '" & fechaInicio & "' AND " &
                            " FECHA_FIN_INCAPACIDAD = '" & fechaFinal & "' AND ESTADO_CARGA = '" &
                            estadoCargaInicial & "'"
                        cls.Ejecutar(sql)
                    End If
                End If
            Next
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
        Try
            If e.Row.RowType = DataControlRowType.DataRow Then
                Dim estadoCarga As String = e.Row.Cells(8).Text
                If estadoCarga = "Radicado ya existe para esta persona con fechas diferentes" Then
                    Dim txtNuevoRadicado As TextBox = CType(e.Row.FindControl("txtNuevoRadicado"), TextBox)
                    Dim imgbttGuardarRadicado As ImageButton = CType(e.Row.FindControl("imgbttGuardarRadicado"), ImageButton)
                    If txtNuevoRadicado IsNot Nothing Then
                        txtNuevoRadicado.Text = e.Row.Cells(1).Text
                        txtNuevoRadicado.Visible = True
                    End If
                    If imgbttGuardarRadicado IsNot Nothing Then
                        imgbttGuardarRadicado.Visible = True
                    End If
                End If
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub imgbttGuardarRadicado_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttGuardar As ImageButton = CType(sender, ImageButton)
            Dim filaSeleccionar As GridViewRow = CType(lbttGuardar.NamingContainer, GridViewRow)
            Dim txtNuevoRadicado As TextBox = CType(filaSeleccionar.FindControl("txtNuevoRadicado"), TextBox)
            Dim estadoCarga As String = filaSeleccionar.Cells(8).Text

            If estadoCarga <> "Radicado ya existe para esta persona con fechas diferentes" Then Exit Sub

            If txtNuevoRadicado Is Nothing OrElse String.IsNullOrWhiteSpace(txtNuevoRadicado.Text) Then
                reportarError("Debe ingresar un número de radicación válido.")
                Exit Sub
            End If

            Dim idRegistro As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0).ToString()
            Dim numIdentificacion As String = filaSeleccionar.Cells(3).Text.Trim()
            Dim nuevoNoRadicacion As String = txtNuevoRadicado.Text.Trim()

            sql = "SELECT COUNT(*) CANTIDAD FROM " & database & "..RADICACIONES WHERE NO_RADICACION = '" &
              nuevoNoRadicacion & "' AND NUMERO_IDENTIFICACION = '" & numIdentificacion & "'"
            Dim cantidad As Integer = Integer.Parse(cls.CrearDS(sql).Tables(0).Rows(0)("CANTIDAD").ToString())

            If cantidad > 0 Then
                reportarAdvertencia("El nuevo número de radicación ya existe para esta persona. Ingrese uno diferente.")
                Exit Sub
            End If

            sql = "UPDATE " & database & "..RADICACIONES_RESULTADO_CARGA SET NO_RADICACION = '" & nuevoNoRadicacion &
              "', ESTADO_CARGA = 'Ok' WHERE ID = " & idRegistro
            cls.Ejecutar(sql)

            reportarExito("Número de radicación actualizado correctamente. El registro quedó en estado Ok.")
            cargarListado()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function vertificarCorreccionesTotales(ByVal numRadicacion As String, ByVal numIdentificacion As String,
                                                   ByVal nitSelec As String, ByVal diagnostico As String,
                                                   ByVal fechaInicio As String, ByVal fechaFinal As String,
                                                   ByVal diasIncap As String, ByVal estadoCarga As String,
                                                   ByVal estadoCargaInicial As String, ByVal origenEnfermedad As String,
                                                   ByVal tipoContingencia As String, ByVal tipoAtencion As String,
                                                   ByVal tipoTramite As String) As Object()
        Try
            Dim validaExisteIncap As Boolean
            Dim validaPosibleExisteIncap As Boolean
            Dim validaEmpleado As Boolean
            Dim validaDiagnostico As Boolean
            Dim validaDias As Boolean
            Dim validaTramite As Boolean
            Dim errorSistema As Boolean
            Dim resultado(1) As Object
            Dim resulTemporalTipoOri As String = "origenIncon"
            Dim fecIni As String = CDate(fechaInicio.Trim()).ToString("yyyy-MM-dd")
            Dim fecFin As String = CDate(fechaFinal.Trim()).ToString("yyyy-MM-dd")
            Try
                Dim resultadoTemporal As String
                sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..RADICACIONES " &
                    " WHERE NO_RADICACION = '" & numRadicacion.Trim() & "' AND NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND FECHA_INICIO_INCAPACIDAD = '" &
                    fecIni & "' AND FECHA_FIN_INCAPACIDAD = '" & fecFin & "' AND " &
                    " NIT = '" & nitSelec.Trim() & "'"
                ds = cls.CrearDS(sql)
                resultadoTemporal = ds.Tables(0).Rows(0)("CANTIDAD").ToString()
                If resultadoTemporal > 0 Then
                    validaExisteIncap = False
                Else
                    validaExisteIncap = True
                End If
            Catch ex As Exception
                errorSistema = True
            End Try
            Try
                Dim resultadoTemporal As String
                sql = " SELECT COUNT(*) AS CANTIDAD FROM " & database & "..RADICACIONES " &
                    " WHERE NIT = '" & nitSelec.Trim() & "' AND NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() &
                    "' AND FECHA_INICIO_INCAPACIDAD <> '" & fecIni & "' AND DateAdd(day,1,FECHA_INICIO_INCAPACIDAD) = '" & fecIni &
                    "' AND DIAS_INCAPACIDAD = '" & diasIncap.Trim() & "' AND DIAGNOSTICO = '" & diagnostico.Trim() &
                    "' OR NIT = '" & nitSelec.Trim() & "' AND NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() &
                    "' AND FECHA_INICIO_INCAPACIDAD <> '" & fecIni & "' AND DateAdd(day,-1,FECHA_INICIO_INCAPACIDAD) = '" & fecIni &
                    "' AND DIAS_INCAPACIDAD = '" & diasIncap.Trim() & "' AND DIAGNOSTICO = '" & diagnostico.Trim() & "' OR " &
                    " NIT = '" & nitSelec.Trim() & "' AND NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND FECHA_INICIO_INCAPACIDAD = '" & fecIni & "'"
                ds = cls.CrearDS(sql)
                resultadoTemporal = ds.Tables(0).Rows(0)("CANTIDAD").ToString()
                If resultadoTemporal > 0 Then
                    validaPosibleExisteIncap = False
                Else
                    validaPosibleExisteIncap = True
                End If
            Catch ex As Exception
                errorSistema = True
            End Try
            Try
                Dim resultadoTemporal As String
                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..EMPLEADO " &
                    "WHERE NUMERO_IDENTIFICACION = '" & numIdentificacion.Trim() & "' AND " &
                    "NIT_EMPRESA = '" & nitSelec.Trim() & "'"
                ds = cls.CrearDS(sql)
                resultadoTemporal = ds.Tables(0).Rows(0)("CANTIDAD").ToString()
                If resultadoTemporal > 0 Then
                    validaEmpleado = True
                Else
                    validaEmpleado = False
                End If
            Catch ex As Exception
                errorSistema = True
            End Try
            Try
                Dim resultadoTemporal As String
                sql = "SELECT COUNT(*) AS CANTIDAD FROM " & database & "..DIAGNOSTICOS" &
                        " WHERE DIAGNOSTICO = '" & diagnostico.Trim() & "'"
                ds = cls.CrearDS(sql)
                resultadoTemporal = ds.Tables(0).Rows(0)("CANTIDAD").ToString()
                If resultadoTemporal > 0 Then
                    validaDiagnostico = True
                Else
                    validaDiagnostico = False
                End If
            Catch ex As Exception
                errorSistema = True
            End Try
            Try
                Dim fechaInicioValid As Date = CDate(fechaInicio)
                Dim fechaFinalValid As Date = CDate(fechaFinal)
                Dim diferencia As TimeSpan = fechaFinalValid - fechaInicioValid
                Dim diferenciaEnDias As Integer = diferencia.Days + 1
                If diferenciaEnDias = diasIncap Then
                    validaDias = True
                Else
                    validaDias = False
                End If
            Catch ex As Exception
                errorSistema = True
            End Try
            Try
                Dim resultadoTemporal As String = ""
                If origenEnfermedad.ToString() = "1" Then
                    If tipoContingencia.ToString() = "1" Then
                        If tipoAtencion.ToString() = "1" Or tipoAtencion.ToString() = "2" Then
                            If tipoTramite.ToString() = "1" Then
                                resultadoTemporal = "Ok"
                            Else
                                resulTemporalTipoOri = "tramiteIncon"
                            End If
                        Else
                            resulTemporalTipoOri = "atencionIncon"
                        End If
                    ElseIf tipoContingencia.ToString() = "4" Then
                        If tipoAtencion.ToString() = "1" Or tipoAtencion.ToString() = "2" Then
                            If tipoTramite.ToString() = "1" Then
                                resultadoTemporal = "Ok"
                            Else
                                resulTemporalTipoOri = "tramiteIncon"
                            End If
                        Else
                            resulTemporalTipoOri = "atencionIncon"
                        End If
                    ElseIf tipoContingencia.ToString() = "5" Then
                        If tipoAtencion.ToString() = "1" Or tipoAtencion.ToString() = "2" Then
                            If tipoTramite.ToString() = "2" Then
                                resultadoTemporal = "Ok"
                            Else
                                resulTemporalTipoOri = "tramiteIncon"
                            End If
                        Else
                            resulTemporalTipoOri = "atencionIncon"
                        End If
                    ElseIf tipoContingencia.ToString() = "6" Then
                        If tipoAtencion.ToString() = "1" Then
                            If tipoTramite.ToString() = "3" Then
                                resultadoTemporal = "Ok"
                            Else
                                resulTemporalTipoOri = "tramiteIncon"
                            End If
                        Else
                            resulTemporalTipoOri = "atencionIncon"
                        End If
                    Else
                        resulTemporalTipoOri = "contingenciaIncon"
                    End If
                ElseIf origenEnfermedad.ToString() = "2" Then
                    If tipoContingencia.ToString() = "3" Then
                        If tipoAtencion.ToString() = "1" Or tipoAtencion.ToString() = "2" Then
                            If tipoTramite.ToString() = "1" Then
                                resultadoTemporal = "Ok"
                            Else
                                resulTemporalTipoOri = "tramiteIncon"
                            End If
                        Else
                            resulTemporalTipoOri = "atencionIncon"
                        End If
                    ElseIf tipoContingencia.ToString() = "2" Then
                        If tipoAtencion.ToString() = "1" Or tipoAtencion.ToString() = "2" Then
                            If tipoTramite.ToString() = "1" Then
                                resultadoTemporal = "Ok"
                            Else
                                resulTemporalTipoOri = "tramiteIncon"
                            End If
                        Else
                            resulTemporalTipoOri = "atencionIncon"
                        End If
                    Else
                        resulTemporalTipoOri = "contingenciaIncon"
                    End If
                Else
                    resulTemporalTipoOri = "origenIncon"
                End If
                If resultadoTemporal = "Ok" Then
                    validaTramite = True
                Else
                    validaTramite = False
                End If
            Catch ex As Exception
                errorSistema = True
            End Try
            If validaEmpleado And validaDiagnostico And validaDias And validaTramite And validaExisteIncap And validaPosibleExisteIncap Then
                resultado(0) = "Ok"
                resultado(1) = True
            ElseIf errorSistema Then
                resultado(0) = "ErrorSistema"
                resultado(1) = False
            Else
                If validaExisteIncap = False Then
                    resultado(0) = "Ya fue ingresada"
                    resultado(1) = False
                ElseIf validaPosibleExisteIncap = False Then
                    resultado(0) = "Posible existe"
                    resultado(1) = False
                ElseIf validaEmpleado = False Then
                    resultado(0) = "Empleado no existe"
                    resultado(1) = False
                ElseIf validaDiagnostico = False Then
                    resultado(0) = "Diagnostico no existe"
                    resultado(1) = False
                ElseIf validaDias = False Then
                    resultado(0) = "Dias incorrectos"
                    resultado(1) = False
                ElseIf validaTramite = False Then
                    resultado(0) = resulTemporalTipoOri
                    resultado(1) = False
                End If
            End If
            Return resultado
        Catch ex As Exception
            Dim resultado(1) As Object
            resultado(0) = "ErrorSistema"
            resultado(1) = False
            Return resultado
        End Try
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