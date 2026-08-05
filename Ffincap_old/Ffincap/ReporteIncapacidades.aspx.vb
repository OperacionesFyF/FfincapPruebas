Public Class ReporteIncapacidades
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
        Catch ex As Exception
            reportarError("Load2 - " & ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnBuscar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnBuscar.Click
        Try
            Dim codemp As String = Session("empresa")?.ToString()
            Dim Email As String = Session("Email")
            Dim nit As String = ""
            Dim codempU As String = ""

            ' Obtener NIT de la empresa activa
            sql = "SELECT NIT FROM " & database & "..EMPRESAS WHERE CODEMP = '" & codemp & "'"
            Dim dsNIT As DataSet = cls.CrearDS(sql)
            If dsNIT IsNot Nothing AndAlso dsNIT.Tables.Count > 0 AndAlso dsNIT.Tables(0).Rows.Count > 0 Then
                nit = dsNIT.Tables(0).Rows(0)("NIT").ToString().Trim()
            End If

            ' Obtener CODEMP del usuario logueado
            sql = "SELECT CODEMP FROM " & database & "..USUARIOS WHERE EMAIL = '" & Email & "'"
            Dim dsUsuario As DataSet = cls.CrearDS(sql)
            If dsUsuario IsNot Nothing AndAlso dsUsuario.Tables.Count > 0 AndAlso dsUsuario.Tables(0).Rows.Count > 0 Then
                codempU = dsUsuario.Tables(0).Rows(0)("CODEMP").ToString().Trim()
            End If

            Dim esFundacion As Boolean = (nit = "99" OrElse nit = "2")
            Dim esHusi As Boolean = (codempU = "7")

            Dim codempresaFinal As String = ""
            If esFundacion Then
                codempresaFinal = ""
            ElseIf nit = "1" Then
                codempresaFinal = ""
            Else
                codempresaFinal = nit
            End If
            Dim parametros As New Dictionary(Of String, Object)
            parametros("FI") = txtFechaInicial.Text.Trim()
            parametros("FF") = txtFechaFinal.Text.Trim()
            parametros("NUMEROIDENTIFICACION") = txtNumeroIdentificacion.Text.Trim()
            parametros("Fundacion") = If(esFundacion, "True", "False")
            parametros("husi") = If(esHusi, "yes", "no")
            parametros("CODEMPRESA") = codempresaFinal

            Session("ReportePath") = "/FFincap/InformeIncap"
            Session("ParametrosReporte") = parametros
            pnlReporte.Visible = True
            ifrmReporte.Attributes("src") = ResolveUrl("~/frmReporte.aspx") & "?t=" & DateTime.Now.Ticks
            ifrmReporte.Attributes("onload") = "aislarReporte(this)"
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