Imports System.Data.SqlClient
Public Class DescuadreTesoreria
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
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
                cargarListadoConTabs()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnBusqueda_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBusqueda.Click
        Try
            cargarBusquedaConTabs()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarListadoConTabs()
        Try
            Dim NIT As String
            Dim sqlNit As String = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sqlNit)
            NIT = ds.Tables(0).Rows(0).Item("NIT").ToString()

            Dim sql As String = "SELECT R.NO_RADICACION, R.NUMERO_IDENTIFICACION, E.APELLIDOS_NOMBRES, " &
                "R.FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD, R.DIAS_INCAPACIDAD, " &
                "H.VALAPR, H.FECPAG, H.OBSERV, H.NUMCOMPAG " &
                "FROM " & database & "..HISPAGOS H " &
                "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                "LEFT JOIN " & database & "..EMPLEADO E ON R.NUMERO_IDENTIFICACION = E.NUMERO_IDENTIFICACION " &
                "WHERE R.ESTADO_INCAPACIDAD = '14' " &
                "AND R.NIT = '" & NIT & "' " &
                "AND H.NUMCOMPAG IN ( " &
                "    SELECT DISTINCT H2.NUMCOMPAG " &
                "    FROM " & database & "..HISPAGOS H2 " &
                "    LEFT JOIN " & database & "..RADICACIONES R2 ON H2.NUMRAD = R2.NUMRAD " &
                "    WHERE R2.NIT = '" & NIT & "' " &
                "    AND R2.ESTADO_INCAPACIDAD <> '14' " &
                ") " &
                "ORDER BY H.NUMCOMPAG, R.FECHA_INICIO_INCAPACIDAD DESC"

            Dim dsData As DataSet = cls.CrearDS(sql)

            If dsData.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
                lblValorInc.Text = "0"
                lblValord.Text = "0"
                lblValorDescuadre.Text = "0"
                Return
            End If

            ' Total solo de los estados 14 que pertenecen a comprobantes mixtos
            Dim sqlTotal14 As String = "SELECT SUM(TRY_CAST(H.VALAPR AS FLOAT)) AS total_14 " &
           "FROM " & database & "..HISPAGOS H " &
           "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
           "WHERE R.ESTADO_INCAPACIDAD = '14' " &
           "AND R.NIT = '" & NIT & "' " &
           "AND H.NUMCOMPAG IN ( " &
           "    SELECT DISTINCT H2.NUMCOMPAG " &
           "    FROM " & database & "..HISPAGOS H2 " &
           "    LEFT JOIN " & database & "..RADICACIONES R2 ON H2.NUMRAD = R2.NUMRAD " &
           "    WHERE R2.NIT = '" & NIT & "' " &
           "    AND R2.ESTADO_INCAPACIDAD <> '14' " &
           ") "

            ' Total de todos los registros de esos comprobantes mixtos (todos los estados)
            Dim sqlTotalOtros As String = "SELECT SUM(TRY_CAST(H.VALAPR AS FLOAT)) AS total_otros " &
          "FROM " & database & "..HISPAGOS H " &
          "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
          "WHERE R.NIT = '" & NIT & "' " &
          "AND H.NUMCOMPAG IN ( " &
          "    SELECT DISTINCT H2.NUMCOMPAG " &
          "    FROM " & database & "..HISPAGOS H2 " &
          "    LEFT JOIN " & database & "..RADICACIONES R2 ON H2.NUMRAD = R2.NUMRAD " &
          "    WHERE R2.ESTADO_INCAPACIDAD = '14' " &
          "    AND R2.NIT = '" & NIT & "' " &
          "    AND EXISTS ( " &
          "        SELECT 1 FROM " & database & "..HISPAGOS H3 " &
          "        LEFT JOIN " & database & "..RADICACIONES R3 ON H3.NUMRAD = R3.NUMRAD " &
          "        WHERE H3.NUMCOMPAG = H2.NUMCOMPAG " &
          "        AND R3.NIT = '" & NIT & "' " &
          "        AND R3.ESTADO_INCAPACIDAD <> '14' " &
          "    ) " &
          ") "

            Dim dtTotal14 As DataTable = cls.CargarDT(sqlTotal14)
            Dim dtTotalOtros As DataTable = cls.CargarDT(sqlTotalOtros)

            Dim total14 As Decimal = 0
            Dim totalOtros As Decimal = 0

            If dtTotal14.Rows.Count > 0 AndAlso Not IsDBNull(dtTotal14.Rows(0)("total_14")) Then
                total14 = Convert.ToDecimal(dtTotal14.Rows(0)("total_14"))
            End If
            If dtTotalOtros.Rows.Count > 0 AndAlso Not IsDBNull(dtTotalOtros.Rows(0)("total_otros")) Then
                totalOtros = Convert.ToDecimal(dtTotalOtros.Rows(0)("total_otros"))
            End If

            lblValorInc.Text = String.Format("{0:n0}", total14)
            lblValord.Text = String.Format("{0:n0}", totalOtros)
            lblValorDescuadre.Text = String.Format("{0:n0}", totalOtros - total14)

            Dim datosAgrupados As List(Of TabData) = AgruparPorRCHUSI(dsData, NIT)
            rptTabs.DataSource = datosAgrupados
            rptTabs.DataBind()
            rptTabContent.DataSource = datosAgrupados
            rptTabContent.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub cargarBusquedaConTabs()
        Try
            Dim palabraAnd As String = " AND "
            Dim queryFiltros As String = ""
            Dim ds As DataSet
            Dim NIT As String

            Dim sqlNit As String = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & Session("empresa") & "'"
            ds = cls.CrearDS(sqlNit)
            NIT = ds.Tables(0).Rows(0).Item("NIT").ToString()

            ' ─── Filtros opcionales ───────────────────────────────────────────
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryFiltros &= palabraAnd & " R.NO_RADICACION = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryFiltros &= palabraAnd & " R.NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryFiltros &= palabraAnd & " H.FECPAG = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusEstado.Text.Trim() <> "" Then
                queryFiltros &= palabraAnd & " H.NUMCOMPAG = '" & Me.txtBusEstado.Text.Trim() & "' "
            End If

            ' ─── Query principal (estado 14 + filtros) ───────────────────────
            Dim queryBase As String =
            "SELECT R.NO_RADICACION, R.NUMERO_IDENTIFICACION, E.APELLIDOS_NOMBRES, " &
            "R.FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD, R.DIAS_INCAPACIDAD, " &
            "H.VALAPR, H.FECPAG, H.OBSERV, H.NUMCOMPAG " &
            "FROM " & database & "..HISPAGOS H " &
            "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
            "LEFT JOIN " & database & "..EMPLEADO E ON R.NUMERO_IDENTIFICACION = E.NUMERO_IDENTIFICACION " &
            "WHERE R.ESTADO_INCAPACIDAD = '14' AND R.NIT = '" & NIT & "' "

            Dim queryFinal As String = queryBase & queryFiltros &
            " ORDER BY H.NUMCOMPAG, R.FECHA_INICIO_INCAPACIDAD DESC"

            Dim dsData As DataSet = cls.CrearDS(queryFinal)

            If dsData.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
                lblValorInc.Text = "0"
                lblValord.Text = "0"
                lblValorDescuadre.Text = "0"
                rptTabs.DataSource = Nothing
                rptTabs.DataBind()
                rptTabContent.DataSource = Nothing
                rptTabContent.DataBind()
                Return
            End If

            ' ─── Total estado 14 con filtros ─────────────────────────────────
            Dim sqlTotal14 As String =
            "SELECT SUM(TRY_CAST(H.VALAPR AS FLOAT)) AS total_14 " &
            "FROM " & database & "..HISPAGOS H " &
            "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
            "WHERE R.ESTADO_INCAPACIDAD = '14' AND R.NIT = '" & NIT & "' " &
            queryFiltros

            ' ─── Total todos los estados en los NUMCOMPAG resultantes ────────
            Dim listaNumcompag As New List(Of String)
            For Each row As DataRow In dsData.Tables(0).Rows
                Dim nc As String = If(IsDBNull(row("NUMCOMPAG")), "", row("NUMCOMPAG").ToString())
                If nc <> "" AndAlso Not listaNumcompag.Contains(nc) Then
                    listaNumcompag.Add(nc)
                End If
            Next

            Dim sqlTotalOtros As String =
            "SELECT SUM(TRY_CAST(H.VALAPR AS FLOAT)) AS total_otros " &
            "FROM " & database & "..HISPAGOS H " &
            "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
            "WHERE R.NIT = '" & NIT & "' " &
            "AND H.NUMCOMPAG IN ('" & String.Join("','", listaNumcompag) & "') "

            ' ─── Ejecutar totales ─────────────────────────────────────────────
            Dim dtTotal14 As DataTable = cls.CargarDT(sqlTotal14)
            Dim dtTotalOtros As DataTable = cls.CargarDT(sqlTotalOtros)

            Dim total14 As Decimal = 0
            Dim totalOtros As Decimal = 0

            If dtTotal14.Rows.Count > 0 AndAlso Not IsDBNull(dtTotal14.Rows(0)("total_14")) Then
                total14 = Convert.ToDecimal(dtTotal14.Rows(0)("total_14"))
            End If
            If dtTotalOtros.Rows.Count > 0 AndAlso Not IsDBNull(dtTotalOtros.Rows(0)("total_otros")) Then
                totalOtros = Convert.ToDecimal(dtTotalOtros.Rows(0)("total_otros"))
            End If

            ' ─── Mostrar totales igual que cargarListadoConTabs ───────────────
            lblValorInc.Text = String.Format("{0:n0}", total14)
            lblValord.Text = String.Format("{0:n0}", totalOtros)
            lblValorDescuadre.Text = String.Format("{0:n0}", totalOtros - total14)

            ' ─── Agrupar y mostrar tabs ───────────────────────────────────────
            Dim datosAgrupados As List(Of TabData) = AgruparPorRCHUSI(dsData, NIT)
            rptTabs.DataSource = datosAgrupados
            rptTabs.DataBind()
            rptTabContent.DataSource = datosAgrupados
            rptTabContent.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Function AgruparPorRCHUSI(ByVal ds As DataSet, ByVal NIT As String) As List(Of TabData)
        Dim resultado As New List(Of TabData)
        Dim grupos As New Dictionary(Of String, List(Of DataRow))

        For Each row As DataRow In ds.Tables(0).Rows
            Dim rcHusi As String = If(IsDBNull(row("NUMCOMPAG")), "SIN RECIBO CAJA", row("NUMCOMPAG").ToString())
            If Not grupos.ContainsKey(rcHusi) Then
                grupos(rcHusi) = New List(Of DataRow)
            End If
            grupos(rcHusi).Add(row)
        Next

        For Each kvp As KeyValuePair(Of String, List(Of DataRow)) In grupos
            Dim sqlTodos As String = "SELECT COUNT(*) AS total_registros, " &
                     "SUM(TRY_CAST(H.VALAPR AS FLOAT)) AS total_valor " &
                     "FROM " & database & "..HISPAGOS H " &
                     "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                     "WHERE H.NUMCOMPAG = '" & kvp.Key & "' " &
                     "AND R.NIT = '" & NIT & "' "

            Dim dtTodos As DataTable = cls.CargarDT(sqlTodos)

            Dim tabData As New TabData With {
            .NUMCOMPAG = kvp.Key,
            .TotalRegistros = kvp.Value.Count,
            .ValorTotal = 0,
            .TotalRegistrosTodos = 0,
            .ValorTotalTodos = 0,
            .Registros = ds.Tables(0).Clone()
        }

            ' Totales estado 14
            For Each row As DataRow In kvp.Value
                tabData.Registros.ImportRow(row)
                If Not IsDBNull(row("VALAPR")) Then
                    tabData.ValorTotal += Convert.ToDecimal(row("VALAPR"))
                End If
            Next

            If dtTodos.Rows.Count > 0 Then
                If Not IsDBNull(dtTodos.Rows(0)("total_registros")) Then
                    tabData.TotalRegistrosTodos = Convert.ToInt32(dtTodos.Rows(0)("total_registros"))
                End If
                If Not IsDBNull(dtTodos.Rows(0)("total_valor")) Then
                    tabData.ValorTotalTodos = Convert.ToDecimal(dtTodos.Rows(0)("total_valor"))
                End If
            End If

            resultado.Add(tabData)
        Next

        resultado.Sort(Function(x, y) x.NUMCOMPAG.CompareTo(y.NUMCOMPAG))
        Return resultado
    End Function
    Public Class TabData
        Public Property NUMCOMPAG As String
        Public Property TotalRegistros As Integer
        Public Property ValorTotal As Decimal
        Public Property TotalRegistrosTodos As Integer
        Public Property ValorTotalTodos As Decimal
        Public Property Registros As DataTable
    End Class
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