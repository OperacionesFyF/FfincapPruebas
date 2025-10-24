Imports DocumentFormat.OpenXml.Wordprocessing
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Imports System.Globalization
Imports System.IO
Imports System.Web.UI
Public Class DescuadreCaja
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
            ' Consulta principal
            Dim sql As String = "SELECT * FROM " & database & "..HISTORIAL_HUSI_NOENCONTRADAS ORDER BY RC_HUSI, FECHA_INICIO_INCAPACIDAD DESC"
            Dim ds As DataSet = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
                lblValorInc.Text = "0"
                lblValord.Text = "0"
                Return
            End If
            Dim sqlTotal As String = "SELECT SUM(TRY_CAST(valor_aprobado AS FLOAT)) AS total_aprobado FROM " & database & "..HISTORIAL_HUSI_NOENCONTRADAS"
            Dim dtTotal As DataTable = cls.CargarDT(sqlTotal)
            Dim totalAprobado As Decimal = 0
            If dtTotal.Rows.Count > 0 AndAlso Not IsDBNull(dtTotal.Rows(0)("total_aprobado")) Then
                totalAprobado = Convert.ToDecimal(dtTotal.Rows(0)("total_aprobado"))
            End If
            lblValorInc.Text = String.Format("{0:n0}", totalAprobado)
            lblValord.Text = ds.Tables(0).Rows.Count.ToString()
            Dim datosAgrupados As List(Of TabData) = AgruparPorRCHUSI(ds)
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
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim queryFinalBase As String
            Dim sql As String = "SELECT NIT FROM " & database & "..HISTORIAL_HUSI_NOENCONTRADAS"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                nit = ds.Tables(0).Rows(0)("NIT").ToString()
            Else
                nit = String.Empty
            End If
            queryInicio = "SELECT * FROM " & database & "..HISTORIAL_HUSI_NOENCONTRADAS WHERE NIT = '" & nit & "' "
            queryInicioBase = "SELECT * FROM " & database & "..HISTORIAL_HUSI_NOENCONTRADAS WHERE NIT = '" & nit & "' "
            queryFinalBase = " ORDER BY RC_HUSI, FECHA_INICIO_INCAPACIDAD DESC"
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " SECUENCIAL_KACTUS = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_PAGO_CONTABILIZACIÓN = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusEstado.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " RC_HUSI = '" & Me.txtBusEstado.Text.Trim() & "' "
            End If
            ds = cls.CrearDS(queryInicio & queryFinalBase)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de búsqueda.")
                rptTabs.DataSource = Nothing
                rptTabs.DataBind()
                rptTabContent.DataSource = Nothing
                rptTabContent.DataBind()
                Return
            End If
            Dim datosAgrupados As List(Of TabData) = AgruparPorRCHUSI(ds)
            rptTabs.DataSource = datosAgrupados
            rptTabs.DataBind()
            rptTabContent.DataSource = datosAgrupados
            rptTabContent.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Function AgruparPorRCHUSI(ByVal ds As DataSet) As List(Of TabData)
        Dim resultado As New List(Of TabData)
        Dim grupos As New Dictionary(Of String, List(Of DataRow))

        For Each row As DataRow In ds.Tables(0).Rows
            Dim rcHusi As String = If(IsDBNull(row("RC_HUSI")), "SIN RC", row("RC_HUSI").ToString())

            If Not grupos.ContainsKey(rcHusi) Then
                grupos(rcHusi) = New List(Of DataRow)
            End If
            grupos(rcHusi).Add(row)
        Next
        For Each kvp As KeyValuePair(Of String, List(Of DataRow)) In grupos
            Dim tabData As New TabData With {
                .RC_HUSI = kvp.Key,
                .TotalRegistros = kvp.Value.Count,
                .ValorTotal = 0,
                .Registros = New DataTable()
            }

            tabData.Registros = ds.Tables(0).Clone()

            For Each row As DataRow In kvp.Value
                tabData.Registros.ImportRow(row)
                If Not IsDBNull(row("VALOR_APROBADO")) Then
                    tabData.ValorTotal += Convert.ToDecimal(row("VALOR_APROBADO"))
                End If
            Next

            resultado.Add(tabData)
        Next

        resultado.Sort(Function(x, y) x.RC_HUSI.CompareTo(y.RC_HUSI))

        Return resultado
    End Function

    ' Clase para almacenar datos de cada tab
    Public Class TabData
        Public Property RC_HUSI As String
        Public Property TotalRegistros As Integer
        Public Property ValorTotal As Decimal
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