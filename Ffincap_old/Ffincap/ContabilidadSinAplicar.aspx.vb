Imports DocumentFormat.OpenXml.Wordprocessing
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Imports System.Globalization
Imports System.IO
Imports System.Web.UI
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

    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            Me.grdConfi.PageIndex = e.NewPageIndex

            If txtBusNumRad.Text.Trim() <> "" OrElse
           txtBusNumIdent.Text.Trim() <> "" OrElse
           txtBusFecIni.Text.Trim() <> "" OrElse
           txtBusFecFF.Text.Trim() <> "" Then

                cargarBusqueda()
            Else
                cargarListado()
            End If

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
            If txtBusNumRad.Text.Trim() <> "" OrElse
               txtBusNumIdent.Text.Trim() <> "" OrElse
               txtBusFecIni.Text.Trim() <> "" OrElse
               txtBusFecFF.Text.Trim() <> "" Then
                cargarBusqueda()
            Else
                cargarListado()
            End If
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
            If txtBusNumRad.Text.Trim() <> "" OrElse
               txtBusNumIdent.Text.Trim() <> "" OrElse
               txtBusFecIni.Text.Trim() <> "" OrElse
               txtBusFecFF.Text.Trim() <> "" Then
                cargarBusqueda()
            Else
                cargarListado()
            End If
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

            If String.IsNullOrEmpty(secuencialNuevo) Then
                reportarError("El secuencial no puede estar vacío.")
                Return
            End If

            Dim secuencialNumero As Integer
            If Not Integer.TryParse(secuencialNuevo, secuencialNumero) Then
                reportarError("El secuencial debe ser un número válido.")
                Return
            End If

            ' ====== ACTUALIZAR CONTABILIDAD ======
            Dim sqlUpdate As String = "UPDATE " & database & "..CONTABILIDAD " &
                              "SET OBSERVACIONES = '" & observaciones.Replace("'", "''") & "', " &
                              "SECUENCIAL_INCAPACIDAD = " & secuencialNuevo & " " &
                              "WHERE SECUENCIAL_INCAPACIDAD = " & secuencialOriginal

            Dim resultado As Integer = cls.Ejecutar(sqlUpdate)

            If resultado > 0 Then
                ' ====== VERIFICAR SI AHORA EXISTE EN HISTORIAL_HUSI ======
                Dim sqlCheck As String = "SELECT COUNT(*) AS Existe " &
                                    "FROM " & database & "..HISTORIAL_HUSI " &
                                    "WHERE SECUENCIAL_KACTUS = '" & secuencialNuevo & "'"

                Dim dsCheck As DataSet = cls.CrearDS(sqlCheck)
                Dim existeEnHusi As Integer = 0

                If dsCheck.Tables(0).Rows.Count > 0 Then
                    existeEnHusi = Convert.ToInt32(dsCheck.Tables(0).Rows(0)("Existe"))
                End If

                ' ====== SI EXISTE EN HISTORIAL_HUSI, ACTUALIZAR HISTORIAL_HUSI Y ESTADOS ======
                If existeEnHusi > 0 Then
                    ' ====== PRIMERO: ACTUALIZAR HISTORIAL_HUSI CON VALORES DE CONTABILIDAD ======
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
                    "DECLARE @origenRegistro VARCHAR(50); " &
                    "DECLARE @numIdentificacion VARCHAR(50); " &
                    "" &
                    "SELECT @numIdentificacion = NUMERO_IDENTIFICACION " &
                    "FROM " & database & "..CONTABILIDAD " &
                    "WHERE SECUENCIAL_INCAPACIDAD = " & secuencialNuevo & "; " &
                    "" &
                    "SELECT " &
                    "    @totalValorCont = SUM(CAST(VALOR AS DECIMAL(18))), " &
                    "    @totalValorAjuste = SUM(CASE WHEN CONCEPTO IN ('223', '224', '225') THEN CAST(VALOR AS DECIMAL(18)) ELSE 0 END), " &
                    "    @fechaAjusteMax = MAX(CASE WHEN CONCEPTO IN ('223', '224', '225') THEN FECHA_ACUMULA ELSE NULL END), " &
                    "    @fechaContabilidadMax = MAX(CASE WHEN CONCEPTO NOT IN ('223', '224', '225') THEN FECHA_ACUMULA ELSE NULL END), " &
                    "    @tieneOtrosConceptos = MAX(CASE WHEN CONCEPTO NOT IN ('223', '224', '225') THEN 1 ELSE 0 END) " &
                    "FROM " & database & "..CONTABILIDAD " &
                    "WHERE SECUENCIAL_INCAPACIDAD = " & secuencialNuevo & " " &
                    "  AND NUMERO_IDENTIFICACION = @numIdentificacion; " &
                    "" &
                    "IF @tieneOtrosConceptos = 0 AND @fechaAjusteMax IS NOT NULL " &
                    "    SET @fechaContabilidadMax = @fechaAjusteMax; " &
                    "" &
                    "SELECT " &
                    "    @valorAprobado = ISNULL(TRY_CAST(VALOR_APROBADO AS DECIMAL(18)), 0), " &
                    "    @valorHusi = ISNULL(TRY_CAST(VALOR_HUSI AS DECIMAL(18)), 0), " &
                    "    @origenRegistro = ISNULL(UPPER(LTRIM(RTRIM(ORIGEN))), '') " &
                    "FROM " & database & "..HISTORIAL_HUSI " &
                    "WHERE SECUENCIAL_KACTUS = '" & secuencialNuevo & "' " &
                    "  AND NO_IDENTIFICACION = TRY_CAST(@numIdentificacion AS BIGINT); " &
                    "" &
                    "SET @diferenciaEPSCont = @valorAprobado - ISNULL(@totalValorCont, 0); " &
                    "SET @diferenciaHusiCont = @valorHusi - ISNULL(@totalValorCont, 0); " &
                    "" &
                    "UPDATE " & database & "..HISTORIAL_HUSI " &
                    "SET " &
                    "    VALOR_CONTABILIDAD = CAST(ISNULL(@totalValorCont, 0) AS BIGINT), " &
                    "    VALOR_AJUSTE = CAST(ISNULL(@totalValorAjuste, 0) AS VARCHAR(50)), " &
                    "    FECHA_AJUSTE_CONTABILIDAD = CASE WHEN @fechaAjusteMax IS NOT NULL THEN @fechaAjusteMax ELSE FECHA_AJUSTE_CONTABILIDAD END, " &
                    "    FECHA_ACUMULA = CASE WHEN @fechaContabilidadMax IS NOT NULL THEN @fechaContabilidadMax ELSE FECHA_ACUMULA END, " &
                    "    VALOR_DIFERENCIA_EPS_CONTABILIDAD = CAST(@diferenciaEPSCont AS BIGINT), " &
                    "    DIF_VALOR_EPS_HUSI = CAST(@diferenciaHusiCont AS VARCHAR(50)), " &
                    "    DIFERENCIA_HUSI_CONTABILIDAD = CAST(@diferenciaHusiCont AS BIGINT) " &
                    "WHERE SECUENCIAL_KACTUS = '" & secuencialNuevo & "' " &
                    "  AND NO_IDENTIFICACION = TRY_CAST(@numIdentificacion AS BIGINT);"

                    Dim resultadoHusi As Integer = cls.Ejecutar(sqlUpdateHusi)

                    ' ====== SEGUNDO: ACTUALIZAR ESTADOS EN CONTABILIDAD ======
                    Dim sqlUpdateEstados As String =
                    ";WITH HUSI_VALIDO AS ( " &
                    "    SELECT " &
                    "        TRY_CAST(SECUENCIAL_KACTUS AS INT) AS SECUENCIAL, " &
                    "        TRY_CAST(VALOR_APROBADO AS DECIMAL(18)) AS VALOR_APROBADO " &
                    "    FROM " & database & "..HISTORIAL_HUSI " &
                    "    WHERE TRY_CAST(SECUENCIAL_KACTUS AS INT) IS NOT NULL " &
                    "        AND TRY_CAST(SECUENCIAL_KACTUS AS INT) = " & secuencialNuevo & " " &
                    "), " &
                    "ORDENADO AS ( " &
                    "    SELECT " &
                    "        C.SECUENCIAL_INCAPACIDAD, " &
                    "        C.CONCEPTO, " &
                    "        CAST(C.VALOR AS DECIMAL(18)) AS VALOR, " &
                    "        H.VALOR_APROBADO, " &
                    "        ROW_NUMBER() OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD ORDER BY C.CONCEPTO) AS POSICION, " &
                    "        SUM(CAST(C.VALOR AS DECIMAL(18))) OVER ( " &
                    "            PARTITION BY C.SECUENCIAL_INCAPACIDAD " &
                    "            ORDER BY C.CONCEPTO " &
                    "            ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW " &
                    "        ) AS ACUMULADO, " &
                    "        SUM(CAST(C.VALOR AS DECIMAL(18))) OVER (PARTITION BY C.SECUENCIAL_INCAPACIDAD) AS TOTAL_CONTABILIDAD " &
                    "    FROM " & database & "..CONTABILIDAD C " &
                    "    LEFT JOIN HUSI_VALIDO H " &
                    "        ON H.SECUENCIAL = C.SECUENCIAL_INCAPACIDAD " &
                    "    WHERE C.SECUENCIAL_INCAPACIDAD = " & secuencialNuevo & " " &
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
                    "            WHEN X.VALOR_APLICADO >= X.VALOR  THEN 'PAGADA' " &
                    "            WHEN X.VALOR_APLICADO < X.VALOR  THEN 'CXC PARCIAL' " &
                    "            ELSE 'CXC' " &
                    "        END, " &
                    "    C.ANTICIPO = " &
                    "        CASE " &
                    "            WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN 0 " &
                    "            WHEN X.VALOR_APLICADO >= X.VALOR  THEN " &
                    "                CASE " &
                    "                    WHEN X.VALOR_APROBADO > X.ACUMULADO THEN CAST((X.VALOR_APROBADO - X.ACUMULADO) AS INT) " &
                    "                    ELSE 0 " &
                    "                END " &
                    "            ELSE 0 " &
                    "        END, " &
                    "    C.FALTANTE = " &
                    "        CASE " &
                    "            WHEN X.VALOR_APROBADO IS NULL OR X.VALOR_APROBADO = 0 THEN CAST(X.VALOR AS VARCHAR(50)) " &
                    "            WHEN X.VALOR_APLICADO < X.VALOR THEN CAST((X.VALOR - X.VALOR_APLICADO) AS VARCHAR(50)) " &
                    "            ELSE '0' " &
                    "        END " &
                    "FROM " & database & "..CONTABILIDAD C " &
                    "INNER JOIN CALCULADO X " &
                    "    ON C.SECUENCIAL_INCAPACIDAD = X.SECUENCIAL_INCAPACIDAD " &
                    "   AND C.CONCEPTO = X.CONCEPTO " &
                    "WHERE C.SECUENCIAL_INCAPACIDAD = " & secuencialNuevo

                    Dim resultadoEstados As Integer = cls.Ejecutar(sqlUpdateEstados)

                    If resultadoHusi >= 0 And resultadoEstados >= 0 Then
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

                If txtBusNumRad.Text.Trim() <> "" OrElse
               txtBusNumIdent.Text.Trim() <> "" OrElse
               txtBusFecIni.Text.Trim() <> "" OrElse
               txtBusFecFF.Text.Trim() <> "" Then
                    cargarBusqueda()
                Else
                    cargarListado()
                End If
            Else
                reportarError("No se pudo actualizar el registro.")
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try

            Dim sql As String
            sql = "SELECT * " &
              "FROM " & database & "..CONTABILIDAD " &
              "WHERE CONTABILIDAD.ORIGEN NOT IN ('EXCEL') and secuencial_incapacidad NOT IN (" &
              "SELECT TRY_CAST(Secuencial_kactus AS INT) FROM " & database & "..historial_husi " &
              "WHERE TRY_CAST(Secuencial_kactus AS INT) IS NOT NULL)  "

            Dim ds As DataSet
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



    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim queryFinalBase As String

            Dim sql As String = "SELECT NIT FROM " & database & "..HISTORIAL_HUSI"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                nit = ds.Tables(0).Rows(0)("NIT").ToString()
            Else
                nit = String.Empty
            End If

            Dim queryBase As String = "SELECT * FROM " & database & "..CONTABILIDAD WHERE NIT = '" & nit & "' "
            Dim querySinHistorial As String = "SELECT * FROM " & database & "..CONTABILIDAD WHERE NIT = '" & nit & "' " &
                                          "AND SECUENCIAL_INCAPACIDAD NOT IN (SELECT SECUENCIAL_KACTUS FROM " & database & "..HISTORIAL_HUSI)"
            Dim queryFinal As String = " ORDER BY FECHA_INICIO_INCAPACIDAD DESC"
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " SECUENCIAL_INCAPACIDAD = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_ACUMULA = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " CONCEPTO = '" & Me.txtBusFecFF.Text.Trim() & "' "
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