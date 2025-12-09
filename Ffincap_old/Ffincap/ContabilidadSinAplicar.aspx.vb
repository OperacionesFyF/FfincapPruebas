Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.Web.UI
Imports DocumentFormat.OpenXml.Wordprocessing
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Public Class ContabilidadSinAplicar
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
    Protected Sub grdConfi_RowCommand(ByVal sender As Object, ByVal e As GridViewCommandEventArgs) Handles grdConfi.RowCommand
        Try
            If e.CommandName = "Asociar" Then
                inicializarError()
                inicializarAdvertencia()
                inicializarExito()
                Dim secuencial As Integer = Convert.ToInt32(e.CommandArgument)
                Dim rowIndex As Integer = Convert.ToInt32(e.CommandSource.FindControl("btnAsociar").Parent.Parent.RowIndex)
                grdConfi.EditIndex = rowIndex
                cargarListadoOBusqueda()
                grdConfi.DataBind()
                reportarExito("Modo Asociar activado. Ahora puede editar el Número de Incapacidad.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.EditIndex = -1
            Me.grdConfi.PageIndex = e.NewPageIndex
            cargarListadoOBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_RowEditing(ByVal sender As Object, ByVal e As GridViewEditEventArgs)
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()
            Me.grdConfi.EditIndex = e.NewEditIndex
            cargarListadoOBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_RowCancelingEdit(ByVal sender As Object, ByVal e As GridViewCancelEditEventArgs)
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()
            Me.grdConfi.EditIndex = -1
            cargarListadoOBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub grdConfi_RowUpdating(ByVal sender As Object, ByVal e As GridViewUpdateEventArgs)
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()
            Dim row As GridViewRow = grdConfi.Rows(e.RowIndex)
            Dim secuencialOriginal As String = grdConfi.DataKeys(e.RowIndex).Value.ToString()
            Dim txtSecuencial As TextBox = CType(row.Cells(1).Controls(0), TextBox)
            Dim secuencialNuevo As String = txtSecuencial.Text.Trim()
            Dim txtObservaciones As TextBox = CType(row.Cells(8).Controls(0), TextBox)
            Dim observaciones As String = txtObservaciones.Text.Trim()
            Dim txtNumeroIncapacidad As TextBox = CType(row.FindControl("txtNumeroIncapacidad"), TextBox)
            Dim numeroIncapacidad As String = txtNumeroIncapacidad.Text.Trim()
            If String.IsNullOrEmpty(secuencialNuevo) Then
                reportarError("El secuencial no puede estar vacío.")
                Return
            End If
            Dim secuencialNumero As Integer
            If Not Integer.TryParse(secuencialNuevo, secuencialNumero) Then
                reportarError("El secuencial debe ser un número válido.")
                Return
            End If
            Dim secuencialOriginalNumero As Integer
            If Not Integer.TryParse(secuencialOriginal, secuencialOriginalNumero) Then
                reportarError("El secuencial original no es válido.")
                Return
            End If
            ' ====== ACTUALIZAR CONTABILIDAD CON PARÁMETROS ======
            Dim sqlUpdate As String = "UPDATE " & database & "..CONTABILIDAD " &
                          "SET OBSERVACIONES = @Observaciones, " &
                          "SECUENCIAL_INCAPACIDAD = @SecuencialNuevo, " &
                          "NUMERO_INCAPACIDAD = @NumeroIncapacidad " &
                          "WHERE SECUENCIAL_INCAPACIDAD = @SecuencialOriginal"
            Dim parametros As New List(Of SqlParameter) From {
            New SqlParameter("@Observaciones", SqlDbType.VarChar, 500) With {.Value = observaciones},
            New SqlParameter("@SecuencialNuevo", SqlDbType.VarChar, 50) With {.Value = secuencialNuevo},
            New SqlParameter("@NumeroIncapacidad", SqlDbType.VarChar, 50) With {.Value = numeroIncapacidad},
            New SqlParameter("@SecuencialOriginal", SqlDbType.VarChar, 50) With {.Value = secuencialOriginal}
        }
            Dim resultado As Integer = cls.EjecutarConParametros(sqlUpdate, parametros)
            If resultado > 0 Then
                ' ====== VERIFICAR SI EXISTE EN HISTORIAL_HUSI CON PARÁMETROS ======
                Dim sqlCheck As String = "SELECT COUNT(*) AS Existe " &
                                "FROM " & database & "..HISTORIAL_HUSI " &
                                "WHERE SECUENCIAL_KACTUS = @SecuencialNuevo " &
                                "OR SECUENCIAL_KACTUS = @NumeroIncapacidad"

                Dim parametrosCheck As New List(Of SqlParameter) From {
                New SqlParameter("@SecuencialNuevo", SqlDbType.VarChar, 50) With {.Value = secuencialNuevo},
                New SqlParameter("@NumeroIncapacidad", SqlDbType.VarChar, 50) With {.Value = numeroIncapacidad}
                    }
                Dim dsCheck As DataSet = cls.CrearDSParametros(sqlCheck, parametrosCheck)
                Dim existeEnHusi As Integer = 0
                If dsCheck IsNot Nothing AndAlso dsCheck.Tables.Count > 0 AndAlso dsCheck.Tables(0).Rows.Count > 0 Then
                    existeEnHusi = Convert.ToInt32(dsCheck.Tables(0).Rows(0)("Existe"))
                End If
                ' ====== SI EXISTE EN HISTORIAL_HUSI, ACTUALIZAR ======
                If existeEnHusi > 0 Then
                    ' ====== ACTUALIZAR HISTORIAL_HUSI ======
                    Dim sqlUpdateHusi As String =
                        "DECLARE @totalValorCont DECIMAL(18) = 0; " &
                        "DECLARE @totalValorAjuste DECIMAL(18) = 0; " &
                        "DECLARE @fechaAjusteMax DATE = NULL; " &
                        "DECLARE @fechaContabilidadMax DATE = NULL; " &
                        "DECLARE @tieneOtrosConceptos BIT = 0; " &
                        "DECLARE @valorAprobado DECIMAL(18); " &
                        "DECLARE @valorHusi DECIMAL(18); " &
                        "DECLARE @diferenciaEPSCont DECIMAL(18); " &
                        "DECLARE @diferenciaHusiCont DECIMAL(18); " &
                        "DECLARE @numIdentificacion VARCHAR(50); " &
                        "DECLARE @DiasContabilidad DECIMAL(18) = 0; " &
                        "" &
                        "SELECT @numIdentificacion = NUMERO_IDENTIFICACION " &
                        "FROM " & database & "..CONTABILIDAD " &
                        "WHERE SECUENCIAL_INCAPACIDAD = @SecuencialNuevo " &
                        "OR NUMERO_INCAPACIDAD = @NumeroIncapacidad; " &
                        "" &
                        "SELECT " &
                        "    @DiasContabilidad = ISNULL(MAX(TRY_CAST(CANTIDAD AS DECIMAL(18))), 0), " &
                        "    @totalValorCont = ISNULL(SUM(TRY_CAST(VALOR AS DECIMAL(18))), 0), " &
                        "    @totalValorAjuste = ISNULL(SUM(CASE WHEN CONCEPTO IN ('223', '224', '225') THEN TRY_CAST(VALOR AS DECIMAL(18)) ELSE 0 END), 0), " &
                        "    @fechaAjusteMax = MAX(CASE WHEN CONCEPTO IN ('223', '224', '225') THEN FECHA_ACUMULA ELSE NULL END), " &
                        "    @fechaContabilidadMax = MAX(CASE WHEN CONCEPTO NOT IN ('223', '224', '225') THEN FECHA_ACUMULA ELSE NULL END), " &
                        "    @tieneOtrosConceptos = MAX(CASE WHEN CONCEPTO NOT IN ('223', '224', '225') THEN 1 ELSE 0 END) " &
                        "FROM " & database & "..CONTABILIDAD " &
                        "WHERE (SECUENCIAL_INCAPACIDAD = @SecuencialNuevo " &
                        "OR NUMERO_INCAPACIDAD = @NumeroIncapacidad) " &
                        "AND NUMERO_IDENTIFICACION = @numIdentificacion; " &
                        "" &
                        "IF @tieneOtrosConceptos = 0 AND @fechaAjusteMax IS NOT NULL " &
                        "    SET @fechaContabilidadMax = @fechaAjusteMax; " &
                        "" &
                        "SELECT " &
                        "    @valorAprobado = ISNULL(TRY_CAST(VALOR_APROBADO AS DECIMAL(18)), 0), " &
                        "    @valorHusi = ISNULL(TRY_CAST(VALOR_HUSI AS DECIMAL(18)), 0) " &
                        "FROM " & database & "..HISTORIAL_HUSI " &
                        "WHERE (SECUENCIAL_KACTUS = @SecuencialNuevoStr OR SECUENCIAL_KACTUS = @NumeroIncapacidad) " &
                        "AND NO_IDENTIFICACION = TRY_CAST(@numIdentificacion AS BIGINT); " &
                        "" &
                        "SET @diferenciaEPSCont = @valorAprobado - @totalValorCont; " &
                        "SET @diferenciaHusiCont = @valorHusi - @totalValorCont; " &
                        "" &
                        "UPDATE " & database & "..HISTORIAL_HUSI " &
                        "SET " &
                        "    VALOR_CONTABILIDAD = CAST(FLOOR(@totalValorCont) AS BIGINT), " &
                        "    VALOR_AJUSTE = CAST(@totalValorAjuste AS VARCHAR(50)), " &
                        "    DIAS_CONTABILIDAD = CAST(@DiasContabilidad AS VARCHAR(50)), " &
                        "    FECHA_AJUSTE_CONTABILIDAD = CASE WHEN @fechaAjusteMax IS NOT NULL THEN @fechaAjusteMax ELSE FECHA_AJUSTE_CONTABILIDAD END, " &
                        "    FECHA_ACUMULA = CASE WHEN @fechaContabilidadMax IS NOT NULL THEN @fechaContabilidadMax ELSE FECHA_ACUMULA END, " &
                        "    VALOR_DIFERENCIA_EPS_CONTABILIDAD = CAST(FLOOR(@diferenciaEPSCont) AS BIGINT), " &
                        "    DIF_VALOR_EPS_HUSI = CAST(@diferenciaHusiCont AS VARCHAR(50)), " &
                        "    DIFERENCIA_HUSI_CONTABILIDAD = CAST(FLOOR(@diferenciaHusiCont) AS BIGINT) " &
                        "WHERE (SECUENCIAL_KACTUS = @SecuencialNuevoStr OR SECUENCIAL_KACTUS = @NumeroIncapacidad) " &
                        "AND NO_IDENTIFICACION = TRY_CAST(@numIdentificacion AS BIGINT);"
                    Dim parametrosHusi As New List(Of SqlParameter) From {
                New SqlParameter("@SecuencialNuevo", SqlDbType.VarChar, 50) With {.Value = secuencialNuevo},
                    New SqlParameter("@SecuencialNuevoStr", SqlDbType.VarChar, 50) With {.Value = secuencialNuevo},
                    New SqlParameter("@NumeroIncapacidad", SqlDbType.VarChar, 50) With {.Value = numeroIncapacidad}
                }
                    Dim resultadoHusi As Integer = cls.EjecutarConParametros(sqlUpdateHusi, parametrosHusi)
                    ' ====== ACTUALIZAR ESTADOS EN CONTABILIDAD ======
                    Dim sqlUpdateEstados As String =
                ";WITH HUSI_VALIDO AS ( " &
                "    SELECT " &
                "        SECUENCIAL_KACTUS AS SECUENCIAL," &
                "         VALOR_APROBADO," &
                "          NO_INCAPACIDAD     " &
                "    FROM " & database & "..HISTORIAL_HUSI " &
                "    WHERE (SECUENCIAL_KACTUS = @SecuencialNuevoStr " &
                "         OR NO_INCAPACIDAD = @NumeroIncapacidad) " &
                "), " &
                "ORDENADO AS ( " &
                "    SELECT " &
                "        C.SECUENCIAL_INCAPACIDAD, " &
                "        C.CONCEPTO, " &
                "        TRY_CAST(C.VALOR AS DECIMAL(18)) AS VALOR, " &
                "        H.VALOR_APROBADO, " &
                "        ROW_NUMBER() OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD ORDER BY C.CONCEPTO) AS POSICION, " &
                "        SUM(TRY_CAST(C.VALOR AS DECIMAL(18))) OVER ( " &
                "            PARTITION BY C.SECUENCIAL_INCAPACIDAD " &
                "            ORDER BY C.CONCEPTO " &
                "            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW " &
                "        ) AS ACUMULADO, " &
                "        SUM(TRY_CAST(C.VALOR AS DECIMAL(18))) OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD) AS TOTAL_CONTABILIDAD " &
                "    FROM " & database & "..CONTABILIDAD C " &
                "    LEFT JOIN HUSI_VALIDO H " &
                "           ON H.SECUENCIAL = C.SECUENCIAL_INCAPACIDAD" &
                "       OR H.NO_INCAPACIDAD = C.NUMERO_INCAPACIDAD" &
                "    WHERE C.SECUENCIAL_INCAPACIDAD = @SecuencialNuevo " &
                "        OR C.NUMERO_INCAPACIDAD = @NumeroIncapacidad " &
                "), " &
                "CALCULADO AS ( " &
                "    SELECT " &
                "        O.SECUENCIAL_INCAPACIDAD, " &
                "        O.CONCEPTO, " &
                "        O.VALOR, " &
                "        O.VALOR_APROBADO, " &
                "        O.TOTAL_CONTABILIDAD, " &
                "        O.ACUMULADO, " &
                "        LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO) AS ACUMULADO_ANTERIOR, " &
                "        CASE " &
                "            WHEN O.VALOR_APROBADO IS NULL OR O.VALOR_APROBADO = 0 THEN 0 " &
                "            WHEN O.VALOR_APROBADO <= LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO) THEN 0 " &
                "            WHEN O.VALOR_APROBADO >= O.ACUMULADO THEN O.VALOR " &
                "            ELSE O.VALOR_APROBADO - LAG(O.ACUMULADO, 1, 0) OVER (PARTITION BY O.SECUENCIAL_INCAPACIDAD ORDER BY O.CONCEPTO) " &
                "        END AS VALOR_APLICADO " &
                "    FROM ORDENADO O " &
                ") " &
                "UPDATE C " &
                "SET " &
                "    C.ESTADO_PROCESO_INICIAL = " &
                "        CASE " &
                "            WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN 'CXC' " &
                "            WHEN X.VALOR_APLICADO >= X.VALOR THEN 'PAGADA' " &
                "            WHEN X.VALOR_APLICADO < X.VALOR THEN 'CXC PARCIAL' " &
                "            ELSE 'CXC' " &
                "        END, " &
                "    C.ANTICIPO = " &
                "        CASE " &
                "             WHEN X.VALOR_APROBADO > X.ACUMULADO THEN CAST(FLOOR(X.VALOR_APROBADO - X.ACUMULADO) AS INT)" &
                "              WHEN X.VALOR_APLICADO >= X.VALOR THEN " &
                "                CASE " &
                "                WHEN X.VALOR_APROBADO > X.ACUMULADO THEN CAST(FLOOR(X.VALOR_APROBADO - X.ACUMULADO) AS VARCHAR(50)) " &
                "                    ELSE 0 " &
                "                END " &
                "            ELSE 0 " &
                "        END, " &
                "    C.FALTANTE = " &
                "        CASE " &
                "            WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN CAST(X.VALOR AS VARCHAR(50)) " &
                "            WHEN X.VALOR_APLICADO < X.VALOR THEN CAST(FLOOR(X.VALOR - X.VALOR_APLICADO) AS VARCHAR(50)) " &
                "            ELSE '0' " &
                "        END " &
                "FROM " & database & "..CONTABILIDAD C " &
                "INNER JOIN CALCULADO X " &
                "    ON C.SECUENCIAL_INCAPACIDAD = X.SECUENCIAL_INCAPACIDAD " &
                "    AND C.CONCEPTO = X.CONCEPTO " &
                "WHERE C.SECUENCIAL_INCAPACIDAD = @SecuencialNuevo " &
                "    OR C.NUMERO_INCAPACIDAD = @NumeroIncapacidad"
                    Dim parametrosEstados As New List(Of SqlParameter) From {
                    New SqlParameter("@SecuencialNuevo", SqlDbType.VarChar, 50) With {.Value = secuencialNuevo},
                    New SqlParameter("@SecuencialNuevoStr", SqlDbType.VarChar, 50) With {.Value = secuencialNuevo},
                    New SqlParameter("@NumeroIncapacidad", SqlDbType.VarChar, 50) With {.Value = numeroIncapacidad}
                }
                    Dim resultadoEstados As Integer = cls.EjecutarConParametros(sqlUpdateEstados, parametrosEstados)
                    If resultadoHusi >= 0 AndAlso resultadoEstados >= 0 Then
                        reportarExito("Registro actualizado correctamente. HISTORIAL_HUSI y estados recalculados.")
                    ElseIf resultadoHusi >= 0 Then
                        reportarAdvertencia("Registro actualizado. HISTORIAL_HUSI actualizado, pero no se pudieron recalcular estados.")
                    Else
                        reportarAdvertencia("Registro actualizado, pero no se pudo actualizar HISTORIAL_HUSI.")
                    End If
                Else
                    reportarExito("Registro actualizado correctamente.")
                End If
                Me.grdConfi.EditIndex = -1
                cargarListadoOBusqueda()
            Else
                reportarError("No se pudo actualizar el registro.")
            End If
        Catch ex As SqlException
            reportarError("Error de base de datos: " & ex.Message)
        Catch ex As Exception
            reportarError("Error inesperado: " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try
            Dim sql As String = "SELECT TOP 100 * " &
                          "FROM " & database & "..CONTABILIDAD " &
                          "WHERE CONTABILIDAD.ORIGEN NOT IN ('EXCEL') " &
                          "AND NOT EXISTS (" &
                          "    SELECT 1 " &
                          "    FROM " & database & "..historial_husi " &
                          "    WHERE (SECUENCIAL_KACTUS = CAST(CONTABILIDAD.secuencial_incapacidad AS VARCHAR(50)) " &
                          "           OR SECUENCIAL_KACTUS = CAST(CONTABILIDAD.numero_incapacidad AS VARCHAR(50))) " &
                          ") " &
                          "ORDER BY fecha_Acumula DESC"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarBusqueda()
        Try
            Dim whereConditions As New List(Of String)

            '------------------------------------------
            '   BASE QUERY (misma de cargarListado)
            '------------------------------------------
            Dim sql As String =
            "SELECT TOP 100 * " &
            "FROM " & database & "..CONTABILIDAD C " &
            "WHERE C.ORIGEN NOT IN ('EXCEL') " &
            "AND NOT EXISTS (" &
            "    SELECT 1 " &
            "    FROM " & database & "..historial_husi H " &
            "    WHERE (H.SECUENCIAL_KACTUS = CAST(C.secuencial_incapacidad AS VARCHAR(50)) " &
            "           OR H.SECUENCIAL_KACTUS = CAST(C.numero_incapacidad AS VARCHAR(50))) " &
            ")"

            '------------------------------------------
            '  OBTENER NIT por defecto
            '------------------------------------------
            Dim nit As String = ""
            Dim sqlNit As String = "SELECT TOP 1 NIT FROM " & database & "..HISTORIAL_HUSI"
            Dim dsNit As DataSet = cls.CrearDS(sqlNit)

            If dsNit.Tables(0).Rows.Count > 0 Then
                nit = dsNit.Tables(0).Rows(0)("NIT").ToString()
            End If

            whereConditions.Add("C.NIT = '" & nit & "'")

            '------------------------------------------
            '  APLICAR FILTROS DEL FORMULARIO
            '------------------------------------------
            If txtBusNumRad.Text.Trim() <> "" Then
                whereConditions.Add("C.SECUENCIAL_INCAPACIDAD = '" & txtBusNumRad.Text.Trim() & "'")
            End If

            If txtBusNumIdent.Text.Trim() <> "" Then
                whereConditions.Add("C.NUMERO_IDENTIFICACION = '" & txtBusNumIdent.Text.Trim() & "'")
            End If

            If txtBusFecIni.Text.Trim() <> "" Then
                whereConditions.Add("CONVERT(date, C.FECHA_ACUMULA) = '" & txtBusFecIni.Text.Trim() & "'")
            End If

            If txtBusFecFF.Text.Trim() <> "" Then
                whereConditions.Add("C.CONCEPTO = '" & txtBusFecFF.Text.Trim() & "'")
            End If

            '------------------------------------------
            '  AGREGAR LOS FILTROS DINÁMICOS
            '------------------------------------------
            If whereConditions.Count > 0 Then
                sql &= " AND " & String.Join(" AND ", whereConditions)
            End If

            sql &= " ORDER BY C.fecha_acumula ASC"

            '------------------------------------------
            '  EJECUTAR CONSULTA
            '------------------------------------------
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
            End If

            grdConfi.DataSource = ds
            grdConfi.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub cargarListadoOBusqueda()
        If txtBusNumRad.Text.Trim() <> "" OrElse
           txtBusNumIdent.Text.Trim() <> "" OrElse
           txtBusFecIni.Text.Trim() <> "" OrElse
           txtBusFecFF.Text.Trim() <> "" Then
            cargarBusqueda()
        Else
            cargarListado()
        End If
    End Sub

    Private Function ObtenerDatosParaExportar() As DataTable
        Dim sql As String

        If txtBusNumRad.Text <> "" OrElse
       txtBusNumIdent.Text <> "" OrElse
       txtBusFecIni.Text <> "" OrElse
       txtBusFecFF.Text <> "" Then
            ' MISMA CONSULTA que cargarBusqueda()
            Dim whereConditions As New List(Of String)

            sql =
        "SELECT * FROM " & database & "..CONTABILIDAD C " &
        "WHERE C.ORIGEN NOT IN ('EXCEL') " &
        "AND NOT EXISTS (" &
        "    SELECT 1 FROM " & database & "..historial_husi H " &
        "    WHERE (H.SECUENCIAL_KACTUS = CAST(C.secuencial_incapacidad AS VARCHAR(50)) " &
        "       OR H.SECUENCIAL_KACTUS = CAST(C.numero_incapacidad AS VARCHAR(50))) ) "

            Dim nit As String = ""
            Dim sqlNit As String = "SELECT TOP 1 NIT FROM " & database & "..HISTORIAL_HUSI"
            Dim dsNit As DataSet = cls.CrearDS(sqlNit)
            If dsNit.Tables(0).Rows.Count > 0 Then
                nit = dsNit.Tables(0).Rows(0)("NIT").ToString()
            End If

            whereConditions.Add("C.NIT = '" & nit & "'")

            If txtBusNumRad.Text.Trim() <> "" Then
                whereConditions.Add("C.SECUENCIAL_INCAPACIDAD = '" & txtBusNumRad.Text.Trim() & "'")
            End If

            If txtBusNumIdent.Text.Trim() <> "" Then
                whereConditions.Add("C.NUMERO_IDENTIFICACION = '" & txtBusNumIdent.Text.Trim() & "'")
            End If

            If txtBusFecIni.Text.Trim() <> "" Then
                whereConditions.Add("CONVERT(date, C.FECHA_ACUMULA) = '" & txtBusFecIni.Text.Trim() & "'")
            End If

            If txtBusFecFF.Text.Trim() <> "" Then
                whereConditions.Add("C.CONCEPTO = '" & txtBusFecFF.Text.Trim() & "'")
            End If

            If whereConditions.Count > 0 Then
                sql &= " AND " & String.Join(" AND ", whereConditions)
            End If

            sql &= " ORDER BY C.fecha_acumula ASC"

        Else
            ' MISMA CONSULTA que cargarListado()
            sql =
        "SELECT TOP 100 * " &
        "FROM " & database & "..CONTABILIDAD " &
        "WHERE CONTABILIDAD.ORIGEN NOT IN ('EXCEL') " &
        "AND NOT EXISTS (" &
        "    SELECT 1 FROM " & database & "..historial_husi " &
        "    WHERE (SECUENCIAL_KACTUS = CAST(CONTABILIDAD.secuencial_incapacidad AS VARCHAR(50)) " &
        "       OR SECUENCIAL_KACTUS = CAST(CONTABILIDAD.numero_incapacidad AS VARCHAR(50))) ) " &
        "ORDER BY fecha_Acumula DESC"
        End If

        Dim ds As DataSet = cls.CrearDS(sql)

        If ds IsNot Nothing AndAlso ds.Tables.Count > 0 Then
            Return ds.Tables(0)
        End If

        Return Nothing
    End Function
    Private Sub ExportarExcel(ByVal dt As DataTable)
        Try
            ' Limpiar la respuesta HTTP
            Response.Clear()
            Response.ClearHeaders()
            Response.ClearContent()
            Response.Buffer = True

            ' Configurar headers para descarga de Excel
            Response.ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            Response.AddHeader("content-disposition", "attachment; filename=Contabilidad_Sin_Aplicar_" & DateTime.Now.ToString("yyyyMMdd_HHmmss") & ".xlsx")
            Response.AddHeader("content-length", "0") ' Se actualizará después

            Using pck As New OfficeOpenXml.ExcelPackage()
                Dim ws = pck.Workbook.Worksheets.Add("Contabilidad Sin Aplicar")

                ' Cargar el DataTable
                ws.Cells("A1").LoadFromDataTable(dt, True)

                ' Formatear encabezados
                Using rng = ws.Cells(1, 1, 1, dt.Columns.Count)
                    rng.Style.Font.Bold = True
                    rng.Style.Fill.PatternType = OfficeOpenXml.Style.ExcelFillStyle.Solid
                    rng.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightBlue)
                    rng.Style.HorizontalAlignment = OfficeOpenXml.Style.ExcelHorizontalAlignment.Center
                End Using

                ' Autoajustar columnas
                ws.Cells.AutoFitColumns()

                ' Agregar filtros
                ws.Cells(1, 1, dt.Rows.Count + 1, dt.Columns.Count).AutoFilter = True

                ' Obtener bytes del archivo
                Dim excelBytes = pck.GetAsByteArray()

                ' Actualizar content-length
                Response.Headers("content-length") = excelBytes.Length.ToString()

                ' Enviar archivo
                Response.BinaryWrite(excelBytes)
                Response.Flush()
            End Using

            ' Terminar la respuesta
            HttpContext.Current.ApplicationInstance.CompleteRequest()

        Catch ex As Exception
            ' Si hay error, mostrar mensaje
            Response.Clear()
            Response.Write("Error al generar el archivo: " & ex.Message)
            Response.End()
        End Try
    End Sub

    Protected Sub btnExportar_Click(sender As Object, e As EventArgs) Handles btnExportar.Click
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()
            Dim dt As DataTable = ObtenerDatosParaExportar()
            If dt IsNot Nothing AndAlso dt.Rows.Count > 0 Then
                ExportarExcel(dt)
            Else
                reportarAdvertencia("No hay datos para exportar.")
            End If

        Catch threadAbort As Threading.ThreadAbortException
        Catch ex As Exception
            reportarError("Error al exportar: " & ex.Message)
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