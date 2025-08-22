Imports Ffincap.clsDatos

Public Class InformeDetTotalAcumIncapacidad
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds, ds2 As DataSet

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

        Dim url As String = ""
        'Dim vl_sTipoProcesos As String

        Try
            ' Redireccionar al reporte    'INT% = ruta del servidor 
            'url = "~/frmReporte.aspx?path=%2fINT%2fInformeDiario"
            url = "~/frmReporte.aspx?path=%2fFFincap%2fReporteDetalleAcumuladoIncapacidad"
            url = url & "**Empresa=" & Session("Empresa")
            url = url & "**cedula=" & Me.txtCedula.Text.Trim.ToUpper
            url = url & "**FechaInicial=" & Me.txtFechaInicial.Text.Trim.ToUpper
            url = url & "**FechaFinal=" & Me.txtFechaFinal.Text.Trim.ToUpper
            url = url & "*N"
            Response.Redirect(url, False)


        Catch ex As Exception
            reportarError(ex.Message)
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