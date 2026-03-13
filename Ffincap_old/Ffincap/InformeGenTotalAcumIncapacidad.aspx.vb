Imports OfficeOpenXml.FormulaParsing.Excel.Functions

Public Class InformeGenTotalAcumIncapacidad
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
            Dim EmailUsuario As String = Session("Email")
            Dim Usuario As String = Session("usuario")
            Dim NombreEmpresa As String = ""
            Dim Nit As String = ""
            Dim parametros As New Dictionary(Of String, Object)

            'Consulta empresa
            Dim sqlNIT As String = "SELECT EMPRESA,NIT FROM " & database & "..empresas WHERE CODEMP = '" & Session("Empresa") & "'"
            Dim dsNIT As DataSet = cls.CrearDS(sqlNIT)

            If dsNIT IsNot Nothing AndAlso dsNIT.Tables.Count > 0 AndAlso dsNIT.Tables(0).Rows.Count > 0 Then
                NombreEmpresa = dsNIT.Tables(0).Rows(0)("EMPRESA").ToString().Trim()
                Nit = dsNIT.Tables(0).Rows(0)("NIT").ToString().Trim()
            End If
            Session("ReportePath") = "/FFincap/ReporteGeneralAcumuladoIncapacidad"

            parametros("Empresa") = Session("Empresa")
            parametros("FechaInicial") = Me.txtFechaInicial.Text.Trim
            parametros("FechaFinal") = Me.txtFechaFinal.Text.Trim
            parametros("DiaTotal") = Me.txtDias.Text.Trim
            parametros("DiaTotalF") = Me.txtDiasF.Text.Trim

            Session("ParametrosReporte") = parametros

            Response.Redirect("~/frmReporte.aspx", False)
            Dim mensaje As String = "Se consulta el reporte detallado de acumulado de la empresa " & NombreEmpresa &
                                " de dias acumulados desde  " & txtDias.Text.Trim().ToUpper() &
                                "hasta los dias " & txtDiasF.Text.Trim().ToUpper() &
                                " desde " & txtFechaInicial.Text.Trim() &
                                " hasta " & txtFechaFinal.Text.Trim()

            Dim logSql As String = "INSERT INTO LOGS (log_message, Fecha, Nivel, USUARIO, PROCESO, IDENTIFICADOR) " &
                       "VALUES ('" & mensaje.Replace("'", "''") & "', " &
                       "CAST(SYSDATETIMEOFFSET() AT TIME ZONE 'SA Pacific Standard Time' AS DATETIME), " &
                       "'INFO', '" & Usuario.Replace("'", "''") & "', 'EMPRESA', '" & Nit & "')"

            cls.Ejecutar(logSql)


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