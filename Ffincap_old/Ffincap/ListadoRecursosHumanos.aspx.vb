Imports DocumentFormat.OpenXml.Wordprocessing
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Imports System.Globalization
Imports System.IO
Imports System.Web.UI
Public Class ListadoRecursosHumanos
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
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            Dim diasIncapacidads As String = ""
            Dim fechaActual As String = TimeZoneInfo.ConvertTime(DateTime.Now, TimeZoneInfo.FindSystemTimeZoneById("SA Pacific Standard Time")).ToString("yyyy-MM-dd HH:mm:ss")
            sql = $"SELECT * FROM {database}..Recursos_Humanos"
            ds = cls.CrearDS(sql)
            Dim dsOriginalRecursos As DataSet = ds.Copy()
            For Each row As DataRow In ds.Tables(0).Rows
                If row("ERROR_CARGA").ToString() <> "REPETIDA" Then
                    sql = $"DELETE FROM {database}..Recursos_Humanos WHERE ERROR_CARGA= 'REPETIDA' "
                    ds = cls.CrearDS(sql)
                End If
                If row("ERROR_CARGA").ToString() <> "Ok" _
                OrElse row("OBSERVACIONES").ToString() = "Error Digitacion" Then Continue For
                Dim numRadicacion = row("SECUENCIAL_INCAPACIDAD").ToString()
                Dim nit = row("NIT").ToString()
                Dim cedula = row("NUMERO_IDENTIFICACION").ToString()
                Dim valorStr = row("VALOR_INCAP").ToString()
                Dim diasStr = row("NUMERO_DIAS").ToString()
                Dim fechaFinalDate As DateTime
                If Not DateTime.TryParse(row("FECHA_FIN").ToString(), fechaFinalDate) Then
                    reportarError($"Fecha fin inválida: {row("FECHA_FIN")}")
                    Continue For
                End If
                Dim fechaInicioIncapDate As DateTime
                If Not DateTime.TryParse(row("FECHA_INICIO").ToString(), fechaInicioIncapDate) Then
                    reportarError($"Fecha inicio inválida: {row("FECHA_INICIO")}")
                    Continue For
                End If
                Dim fechaInicioIncapStr = fechaInicioIncapDate.ToString("yyyy-MM-dd")
                Dim fechaFinalStr = fechaFinalDate.ToString("yyyy-MM-dd")
                Dim entidad = row("NOMBRE_ENTIDAD").ToString()
                Dim nombres = row("APELLIDOS_NOMBRES").ToString()
                Dim observaciones = row("OBSERVACIONES").ToString()
                Dim numIncap = row("NUMERO_INCAPACIDAD").ToString()
                Dim nombreConcepto = row("NOMBRE_CONCEPTO").ToString()
                Dim rango = row("RANGO").ToString()
                sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES WHERE NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{cedula}' AND TXTMEDTELCTO = '{numRadicacion}'"
                ds = cls.CrearDS(sql)
                Dim dt As DataTable = ds.Tables(0)
                If dt.Rows.Count = 0 Then
                    sql = $"SELECT TOP 1 * FROM {database}..RADICACIONES WHERE " &
                      $"NIT = '{nit}' AND NUMERO_IDENTIFICACION = '{cedula}' AND (" &
                      $"FECHA_INICIO_INCAPACIDAD = '{fechaInicioIncapStr}' OR " &
                      $"DATEADD(DAY, 1, FECHA_INICIO_INCAPACIDAD) = '{fechaInicioIncapStr}' OR " &
                      $"DATEADD(DAY, -1, FECHA_INICIO_INCAPACIDAD) = '{fechaInicioIncapStr}' OR " &
                      $"DATEADD(DAY, DIAS_INCAPACIDAD, FECHA_INICIO_INCAPACIDAD) = '{fechaInicioIncapStr}' OR " &
                      $"FECHA_FIN_INCAPACIDAD = '{fechaFinalStr}' OR " &
                      $"DATEADD(DAY, 1, FECHA_FIN_INCAPACIDAD) = '{fechaFinalStr}' OR " &
                      $"DATEADD(DAY, -1, FECHA_FIN_INCAPACIDAD) = '{fechaFinalStr}')" &
                      " ORDER BY CASE " &
                      $"WHEN FECHA_INICIO_INCAPACIDAD = '{fechaInicioIncapStr}' THEN 0 " &
                      $"WHEN DATEADD(DAY, DIAS_INCAPACIDAD, FECHA_INICIO_INCAPACIDAD) = '{fechaInicioIncapStr}' THEN 1 " &
                      "ELSE 2 END"
                    ds = cls.CrearDS(sql)
                    dt = ds.Tables(0)
                End If
                If dt.Rows.Count = 0 Then
                    reportarError($"No se encontraron datos para la radicación: {numRadicacion}")
                    Continue For
                End If
                Dim reg As DataRow = dt.Rows(0)
                Dim noRad = If(IsDBNull(reg("NO_RADICACION")), "", reg("NO_RADICACION").ToString())
                Dim fechaRad = If(IsDBNull(reg("FECHA_RECEPCION")), "", Convert.ToDateTime(reg("FECHA_RECEPCION")).ToString("yyyy-MM-dd"))
                Dim ano = If(String.IsNullOrEmpty(fechaRad), "", Convert.ToDateTime(fechaRad).Year.ToString())
                diasIncapacidads = If(IsDBNull(reg("DIAS_INCAPACIDAD")), "", reg("DIAS_INCAPACIDAD").ToString())
                Dim tipoContingencia = If(IsDBNull(reg("TIPO_CONTINGENCIA")), "", reg("TIPO_CONTINGENCIA").ToString())
                Dim descripcionContingencia As String = ""
                If tipoContingencia <> "" Then
                    Dim dsCont = cls.CrearDS($"SELECT DESCRIPCION_TIPO_CONTINGENCIA FROM {database}..TIPOS_CONTINGENCIAS WHERE TIPO_CONTINGENCIA = '{tipoContingencia}'")
                    If dsCont.Tables(0).Rows.Count > 0 Then
                        descripcionContingencia = dsCont.Tables(0).Rows(0)("DESCRIPCION_TIPO_CONTINGENCIA").ToString()
                    End If
                End If
                Dim fechaInicio, fechaFin As DateTime
                If Not DateTime.TryParse(reg("FECHA_INICIO_INCAPACIDAD").ToString(), fechaInicio) Then
                    reportarError($"Fecha inicio inválida: {reg("FECHA_INICIO_INCAPACIDAD")}")
                    Continue For
                End If
                If Not DateTime.TryParse(reg("FECHA_FIN_INCAPACIDAD").ToString(), fechaFin) Then
                    reportarError($"Fecha fin inválida: {reg("FECHA_FIN_INCAPACIDAD")}")
                    Continue For
                End If
                Dim estadoIncapacidad = If(IsDBNull(reg("ESTADO_INCAPACIDAD")), "", reg("ESTADO_INCAPACIDAD").ToString())
                Dim numrad = reg("NUMRAD").ToString()
                Dim prorroga = If(IsDBNull(reg("PRORGA")), "", reg("PRORGA").ToString())
                Dim dsRta = cls.CrearDS($"SELECT MAX(NUMDIAREC) AS NUMDIAREC, MAX(VALAPR) AS VALAPR FROM {database}..RTAEPS WHERE NUMRAD = '{numrad}'")
                Dim diasReconocidos = If(dsRta.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(dsRta.Tables(0).Rows(0)("NUMDIAREC")), dsRta.Tables(0).Rows(0)("NUMDIAREC").ToString(), "")
                Dim valorPagadoStr = If(dsRta.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(dsRta.Tables(0).Rows(0)("VALAPR")), dsRta.Tables(0).Rows(0)("VALAPR").ToString(), "")
                Dim diasInt As Integer = If(Not Integer.TryParse(diasStr, diasInt), 0, diasStr)
                Dim valorDouble As Double = If(Not Double.TryParse(valorStr, valorDouble), 0, valorStr)
                Dim valorPagadoDouble As Double = If(Not Double.TryParse(valorPagadoStr, valorPagadoDouble), 0, valorPagadoStr)
                Dim diferenciaValor = valorPagadoDouble - valorDouble
                Dim estadoCargueInicial As String
                Select Case estadoIncapacidad
                    Case "7"
                        estadoCargueInicial = "PAGADA"
                    Case "11"
                        estadoCargueInicial = "CXC PAGO PARCIAL"
                    Case "9"
                        estadoCargueInicial = "GASTO"
                    Case "2", "12"
                        estadoCargueInicial = "CXC"
                    Case Else
                        If prorroga = "S" OrElse diasInt > 2 Then
                            estadoCargueInicial = "CXC"
                        ElseIf nombreConcepto = 540 Then
                            estadoCargueInicial = "PAGADA"
                        Else
                            estadoCargueInicial = "CXC"
                        End If
                End Select
                Dim dsHisPagos = cls.CrearDS($"SELECT * FROM {database}..HISPAGOS WHERE NUMRAD='{numrad}'")
                Dim existeRad = dsHisPagos.Tables(0).Rows.Count
                If existeRad > 0 AndAlso Not String.IsNullOrEmpty(noRad) Then
                    Dim sqlPagos As String = $"SELECT COALESCE(SUM(VALAPR), 0) FROM {database}..HISPAGOS WHERE NUMRAD = '{numrad}'"
                    Dim valapr As Double = Convert.ToDouble(cls.EjecutarScalar(sqlPagos))
                    cls.Ejecutar($"UPDATE {database}..RADICACIONES SET VALINC = {valorDouble}, TXTMEDTELCTO ='{numRadicacion}' WHERE NO_RADICACION = '{noRad}'")
                    Dim sqlValInc As String = $"SELECT COALESCE(VALINC, 0) FROM {database}..RADICACIONES WHERE NO_RADICACION = '{noRad}'"
                    Dim valinc As Double = Convert.ToDouble(cls.EjecutarScalar(sqlValInc))
                    Dim variacionCincoPorc As Double = valinc * 0.05
                    Dim nuevoEstado As String = If(valapr >= (valinc - variacionCincoPorc), "7", "11")
                    sql = $"UPDATE {database}..RADICACIONES SET ESTADO_INCAPACIDAD = '{nuevoEstado}' WHERE NO_RADICACION = '{noRad}'"
                    cls.Ejecutar(sql)
                    Dim rowPago As DataRow = dsHisPagos.Tables(0).Rows(0)
                    Dim diasIncapacidad = rowPago("NUMDIAREC").ToString()
                    Dim valorAprobado = rowPago("VALAPR").ToString()
                    Dim NUMCOMPAG = rowPago("NUMCOMPAG").ToString()
                    Dim FECPAG = rowPago("FECPAG").ToString()
                    ' ?? 1. OBTENER VALOR TOTAL Y FECHA_ACUMULA DESDE CONTABILIDAD
                    Dim sqlContab As String = $"SELECT SUM(VALOR) AS TOTAL_VALOR, MAX(FECHA_ACUMULA) AS FECHA_ACUMULA 
                            FROM {database}..CONTABILIDAD 
                            WHERE SECUENCIAL_INCAPACIDAD = '{numRadicacion}'"
                    Dim dsContab As DataSet = cls.CrearDS(sqlContab)
                    Dim totalContabilidad As Decimal = 0
                    Dim fechaAcumulaStr As String = ""

                    If dsContab.Tables(0).Rows.Count > 0 Then
                        Dim rowCont As DataRow = dsContab.Tables(0).Rows(0)
                        If Not IsDBNull(rowCont("TOTAL_VALOR")) Then totalContabilidad = Convert.ToDecimal(rowCont("TOTAL_VALOR"))
                        If Not IsDBNull(rowCont("FECHA_ACUMULA")) Then fechaAcumulaStr = Convert.ToDateTime(rowCont("FECHA_ACUMULA")).ToString("yyyy-MM-dd")
                    End If
                    Dim valorAprobadoDouble As Double = 0
                    Double.TryParse(valorAprobado, valorAprobadoDouble)
                    Dim diferencia As Double = valorDouble - valorAprobadoDouble
                    cls.Ejecutar($"
INSERT INTO {database}..HISTORIAL_HUSI (
    NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, APELLIDOS_NOMBRES, 
    FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_RECONOCIDOS, OBSERVACIONES, ANO_RECEPCION, 
    NO_INCAPACIDAD, TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL, DIAS_INCAPACIDAD, VALOR_APROBADO,
    PERIODO_PLANTILLA, DIF_VALOR_EPS_HUSI, RC_HUSI, FECHA_PAGO_CONTABILIZACIÓN,
    VALOR_CONTABILIDAD, FECHA_ACUMULA
) VALUES (
    '{noRad}', '{numRadicacion}', '{nit}', '{entidad}', '{valorDouble}', '{cedula}', '{nombres}', 
    '{fechaInicio:yyyy-MM-dd}', '{fechaFin:yyyy-MM-dd}', '{diasIncapacidad}', '{observaciones}', '{ano}', '{numIncap}', 
    '{nombreConcepto}', '{descripcionContingencia}', '{estadoCargueInicial}', '{diasReconocidos}', '{valorAprobado}',
    '{rango.ToString().Replace("'", "''")}', '{diferencia}', '{NUMCOMPAG}', {If(String.IsNullOrEmpty(FECPAG), "NULL", $"'{CDate(FECPAG).ToString("yyyy-MM-dd")}'")},
    {totalContabilidad.ToString().Replace(",", ".")}, {If(String.IsNullOrEmpty(fechaAcumulaStr), "NULL", $"'{fechaAcumulaStr}'")}
)")

                    cls.Ejecutar($"DELETE FROM {database}..Recursos_Humanos WHERE SECUENCIAL_INCAPACIDAD = '{numRadicacion}' AND ERROR_CARGA = 'Ok'")
                    reportarExito("Se cargaron correctamente las incapacidades.")
                Else
                    cls.Ejecutar($"
                    INSERT INTO {database}..HISTORIAL_HUSI (
                        NO_RADICACION, SECUENCIAL_KACTUS, NIT, EPS, VALOR_HUSI, NO_IDENTIFICACION, APELLIDOS_NOMBRES, 
                        FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, DIAS_INCAPACIDAD, OBSERVACIONES, ANO_RECEPCION, 
                        NO_INCAPACIDAD, TIPO_INCAPACIDAD, CONTINGENCIA, ESTADO_CARGUE_INICIAL,
                        PERIODO_PLANTILLA) 
                    VALUES (
                        '{noRad}', '{numRadicacion}', '{nit}', '{entidad}', '{valorDouble}', '{cedula}', '{nombres}', 
                        '{fechaInicio:yyyy-MM-dd}', '{fechaFin:yyyy-MM-dd}', '{diasIncapacidads}', '{observaciones}', '{ano}', '{numIncap}', 
                        '{nombreConcepto}', '{descripcionContingencia}', '{estadoCargueInicial}',
                        '{rango.ToString().Replace("'", "''")}')")
                    cls.Ejecutar($"UPDATE {database}..RADICACIONES SET VALINC = {valorDouble}, TXTMEDTELCTO ='{numRadicacion}' WHERE NO_RADICACION = '{noRad}'")
                    cls.Ejecutar($"
                    INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) 
                    VALUES (
                        '(hUSI Secuencial: {numRadicacion} para la empresa con NIT {nit}', '{fechaActual}', 
                        'INFO', '{Session("usuario")}', 'Carga Contabilidad HUSI', '{numRadicacion}')")
                    cls.Ejecutar($"DELETE FROM {database}..Recursos_Humanos WHERE SECUENCIAL_INCAPACIDAD = '{numRadicacion}' AND ERROR_CARGA = 'Ok'")
                    cls.Ejecutar($"
                    INSERT INTO logs (log_message, Fecha, Nivel, USUARIO, PROCESO) 
                    VALUES (
                        'Eliminado de listado sin coincidir - SECUENCIAL_INCAPACIDAD={numRadicacion}', 
                        SYSDATETIMEOFFSET() AT TIME ZONE 'UTC' AT TIME ZONE 'SA Pacific Standard Time',
                        'INFO', '{Session("usuario")}', 'EliminarSinConcidir')")
                    reportarExito("Se cargaron correctamente las incapacidades.")
                End If
                Dim sqlBuscaHistorial As String = $"SELECT VALOR_APROBADO FROM {database}..HISTORIAL_HUSI WHERE SECUENCIAL_KACTUS = '{numRadicacion}' AND NO_IDENTIFICACION = '{cedula}'"
                ds = cls.CrearDS(sqlBuscaHistorial)
                If ds.Tables(0).Rows.Count > 0 Then
                    Dim valorAprobado As Decimal
                    Decimal.TryParse(ds.Tables(0).Rows(0)("VALOR_APROBADO").ToString().Replace(",", "."), Globalization.NumberStyles.Any, CultureInfo.InvariantCulture, valorAprobado)
                    Dim valordi As Decimal
                    Dim sqlValor As String = $"SELECT SUM(VALOR) AS TOTAL_VALOR FROM {database}..CONTABILIDAD WHERE SECUENCIAL_INCAPACIDAD = '{numRadicacion}' AND NUMERO_IDENTIFICACION = '{cedula}'"
                    Dim dsValor As DataSet = cls.CrearDS(sqlValor)
                    Dim totalValor As Decimal = 0
                    If dsValor IsNot Nothing AndAlso dsValor.Tables(0).Rows.Count > 0 AndAlso Not IsDBNull(dsValor.Tables(0).Rows(0)("TOTAL_VALOR")) Then
                        totalValor = Convert.ToDecimal(dsValor.Tables(0).Rows(0)("TOTAL_VALOR"))
                        valordi = valorAprobado - totalValor
                    End If
                    Dim diferencia As Decimal = valorAprobado - totalValor
                    Dim sqlActualiza As String = $"UPDATE {database}..HISTORIAL_HUSI 
                                SET VALOR_DIFERENCIA_EPS_CONTABILIDAD = {diferencia.ToString().Replace(",", ".")}, 
                                    VALOR_CONTABILIDAD = {totalValor},
                                    DIF_VALOR_EPS_HUSI ={valordi}
                                WHERE SECUENCIAL_KACTUS = '{numRadicacion}' 
                                  AND NO_IDENTIFICACION = '{cedula}'"
                    cls.Ejecutar(sqlActualiza)
                End If
            Next
            grdConfi.DataSource = If(dsOriginalRecursos.Tables(0).Rows.Count > 0, dsOriginalRecursos, Nothing)
            grdConfi.DataBind()
            btnCargar.Visible = (dsOriginalRecursos.Tables(0).Rows.Count > 0)
        Catch ex As Exception
            reportarError("Error al cargar datos: " & ex.Message)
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
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try

            sql = "SELECT  * " &
            " FROM " & database & "..Recursos_Humanos"
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles grdConfi.RowDataBound
        If e.Row.RowType = DataControlRowType.DataRow Then
            Dim ERROR_CARGA As String = DataBinder.Eval(e.Row.DataItem, "ERROR_CARGA").ToString()
            Dim imgbtt As ImageButton = CType(e.Row.FindControl("imgbttCargar"), ImageButton)
            If imgbtt IsNot Nothing Then
                imgbtt.Visible = (ERROR_CARGA <> "REPETIDA")
            End If
        End If
    End Sub

    Protected Sub btnActualizar_Click(sender As Object, e As EventArgs)
        Try
            cargarListado()
        Catch ex As Exception
            reportarError("Error al actualizar los datos: " & ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim queryFinalBase As String

            Dim sql As String = "SELECT NIT FROM " & database & "..Recursos_Humanos"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                nit = ds.Tables(0).Rows(0)("NIT").ToString()
            Else
                nit = String.Empty
            End If
            queryInicio = "SELECT * FROM " & database & "..Recursos_Humanos WHERE NIT = '" & nit & "' "
            queryInicioBase = "SELECT FROM " & database & "..Recursos_Humanos WHERE NIT = '" & nit & "' "
            queryFinalBase = " ORDER BY FECHA_INICIO DESC"
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " SECUENCIAL_INCAPACIDAD = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_INICIO = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_RADICACION = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If

            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio & queryFinalBase)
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
    Protected Sub imgbttCargar_Click(sender As Object, e As ImageClickEventArgs)
        Dim imgBtn As ImageButton = CType(sender, ImageButton)
        Dim row As GridViewRow = CType(imgBtn.NamingContainer, GridViewRow)
        Dim rowIndex As Integer = row.RowIndex

        If grdConfi.DataKeys.Count > rowIndex Then
            Dim secuencialObj = grdConfi.DataKeys(rowIndex).Value
            If secuencialObj IsNot Nothing AndAlso IsNumeric(secuencialObj) Then
                Dim secuencial As Integer = Convert.ToInt32(secuencialObj)
                Session("secuencial") = secuencial
                Response.Redirect("CargarManualRecursosHumanos.aspx")
            Else
                lblError.Text = "No se pudo recuperar el valor del secuencial."
            End If
        Else
            lblError.Text = "Índice de fila inválido."
        End If
    End Sub
    Protected Sub btnDescargarExcel_Click(sender As Object, e As EventArgs)
        descargarExcelRecursosHumanos()
    End Sub
    Private Sub descargarExcelRecursosHumanos()
        Try
            Dim sql As String = $"SELECT * FROM {database}..Recursos_Humanos ORDER BY SECUENCIAL_INCAPACIDAD DESC"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarError("No hay registros en Recursos_Humanos para exportar.")
                Return
            End If
            Dim wb As New ClosedXML.Excel.XLWorkbook()
            Dim ws = wb.Worksheets.Add("Recursos Humanos")
            ws.Cell(1, 1).InsertTable(ds.Tables(0))
            Dim fileName = $"RecursosHumanos_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx"
            Dim filePath = Server.MapPath("~/TempExcel/" & fileName)
            Dim carpetaTemporal = Path.GetDirectoryName(filePath)
            If Not Directory.Exists(carpetaTemporal) Then Directory.CreateDirectory(carpetaTemporal)
            wb.SaveAs(filePath)
            Response.Clear()
            Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            Response.AppendHeader("Content-Disposition", $"attachment; filename={fileName}")
            Response.TransmitFile(filePath)
            Response.End()
        Catch ex As Exception
            reportarError("Error al generar Excel: " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim prefijos As String() = {"lbl", "txt", "img", "tbl", "btn", "ddl", "gv", "mvi", "check"}
            Dim content As ContentPlaceHolder = DirectCast(Page.FindControl("ContentPlaceHolder2"), ContentPlaceHolder)
            If content IsNot Nothing Then
                OcultarControles(content.Controls, prefijos)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub OcultarControles(ByVal controls As System.Web.UI.ControlCollection, ByVal prefijos As String())
        For Each ctrl As System.Web.UI.Control In controls
            If ctrl.ID IsNot Nothing Then
                For Each prefijo As String In prefijos
                    If ctrl.ID.ToLower().StartsWith(prefijo.ToLower()) Then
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