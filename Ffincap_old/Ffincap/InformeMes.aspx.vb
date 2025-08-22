Imports Ffincap.clsDatos
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Public Class InformeMes
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds, ds2 As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()

            'If Not IsPostBack Then
            '    cargarValoresForma()
            'End If

        Catch ex As Exception
            reportarError("Load2 - " & ex.Message)
        End Try
    End Sub

#End Region
#Region "Acciones objetos"
    Protected Sub btnBuscar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBuscar.Click
        Try
            Dim mesSeleccionado As Integer = If(String.IsNullOrEmpty(ddlMes.SelectedValue), 0, Convert.ToInt32(ddlMes.SelectedValue))


            Dim listaAniosSeleccionados As New List(Of String)
            For Each item As ListItem In ddlAnios.Items
                If item.Selected Then
                    listaAniosSeleccionados.Add(item.Value)
                End If
            Next

            If listaAniosSeleccionados.Count = 0 Then
                lblAdvertencia.Text = "Debe seleccionar al menos un año o histórico."
                lblAdvertencia.Visible = True
                imgAdvertencia.Visible = True
                Exit Sub
            End If

            Dim listaEstadosSeleccionados As New List(Of String)
            For Each item As ListItem In ddlEstados.Items
                If item.Selected Then
                    listaEstadosSeleccionados.Add(item.Value)
                End If
            Next
            Dim estadosSeleccionados As String = String.Join(",", listaEstadosSeleccionados)

            Dim historicoSeleccionado As Boolean = listaAniosSeleccionados.Contains("todos")

            Dim sql As String = "SELECT NIT FROM " & database & "..empresas WHERE CODEMP = '" & Session("empresa") & "'"
            Dim ds = cls.CrearDS(sql)

            If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                Dim nit = ds.Tables(0).Rows(0)("NIT").ToString()
                If nit = "99" OrElse nit = "1" Then
                    nit = ""
                End If


                Dim parametros As New Dictionary(Of String, Object)
                parametros("CODEMPRESA") = nit

                If historicoSeleccionado Then
                    parametros("FI") = "1900-01-01"
                    parametros("FF") = "2099-12-31"
                ElseIf mesSeleccionado = 0 Then
                    Dim anioMin = listaAniosSeleccionados.Min(Function(a) Convert.ToInt32(a))
                    Dim anioMax = listaAniosSeleccionados.Max(Function(a) Convert.ToInt32(a))
                    parametros("FI") = New Date(anioMin, 1, 1).ToString("yyyy-MM-dd")
                    parametros("FF") = New Date(anioMax, 12, 31).ToString("yyyy-MM-dd")
                Else
                    Dim anioMin = listaAniosSeleccionados.Min(Function(a) Convert.ToInt32(a))
                    Dim anioMax = listaAniosSeleccionados.Max(Function(a) Convert.ToInt32(a))
                    Dim fechaInicio As New Date(anioMin, mesSeleccionado, 1)
                    Dim fechaFin As Date = New Date(anioMax, mesSeleccionado, 1).AddMonths(1).AddDays(-1)
                    parametros("FI") = fechaInicio.ToString("yyyy-MM-dd")
                    parametros("FF") = fechaFin.ToString("yyyy-MM-dd")
                End If

                parametros("ESTADO") = estadosSeleccionados


                Session("ParametrosReporte") = parametros
                Session("ReportePath") = "/FFincap/InformeMes"

                Response.Redirect("~/frmReporte.aspx", False)
            Else
                lblAdvertencia.Text = "No se encontró el NIT para la empresa."
                lblAdvertencia.Visible = True
                imgAdvertencia.Visible = True
            End If

        Catch ex As Exception
            lblError.Text = ex.Message
            lblError.Visible = True
            imgError.Visible = True
        End Try
    End Sub

#End Region
#Region "Funciones usuario"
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