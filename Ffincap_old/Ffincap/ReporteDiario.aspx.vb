Imports System.Data.Common

Public Class ReporteDiario
    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet

#End Region

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        If Not IsPostBack Then

            If Not Me.IsPostBack Then
                'Dim dt As New DataTable()
                'dt.Columns.AddRange(New DataColumn() {New DataColumn("R_NO_RADICACION", GetType(Integer)),
                '                                       New DataColumn("Nombre", GetType(String)),
                '                                       New DataColumn("Ciudad", GetType(String))})
                '
                'sql = " SELECT R.NO_RADICACION AS R_NO_RADICACION, R.FECHA_RECEPCION AS R_FECHA_RECEPCION, R.FECRECEMP AS R_FECRECEMP, R.NUMERO_IDENTIFICACION AS R_NUMERO_IDENTIFICACION,
                '    E.APELLIDOS_NOMBRES AS E_APELLIDOS_NOMBRES, R.FECHA_INICIO_INCAPACIDAD AS R_FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD AS R_FECHA_FIN_INCAPACIDAD,
                '    R.DIAS_INCAPACIDAD AS R_DIAS_INCAPACIDAD, E.AREA AS E_AREA, E.NO_CARNE AS E_NO_CARNE, E.TELEFONO AS E_TELEFONO, E.CELULAR AS E_CELULAR, EMP.EMPRESA AS EMP_EMPRESA, EP.NOMBRE_EPS AS EP_NOMBRE_EPS,
                '    AF.NOMBRE_AFP AS AF_NOMBRE_AFP, AR.NOMBRE_ARL AS AR_NOMBRE_ARL, R.OBSERV AS R_OBSERV, R.TOTAL_DOCUMENTOS_ENTREGADOS AS R_TOTAL_DOCUMENTOS_ENTREGADOS,
                '    R.PRORGA AS R_PRORGA, R.DIAGNOSTICO AS R_DIAGNOSTICO, D.DESCRIPCION_DIAGNOSTICO AS D_DESCRIPCION_DIAGNOSTICO, ORE.DESCRIPCION_ORIGEN_ENFERMEDAD AS ORE_DESCRIPCION_ORIGEN_ENFERMEDAD,
                '    TC.DESCRIPCION_TIPO_CONTINGENCIA AS TC_DESCRIPCION_TIPO_CONTINGENCIA, TA.DESCRIPCION_TIPO_ATENCION AS TA_DESCRIPCION_TIPO_ATENCION, 
                '    TR.DESCRIPCION_TRAMITE AS TR_DESCRIPCION_TRAMITE, R.TXTMEDRM AS R_TXTMEDRM, R.TXTMEDNOM AS R_TXTMEDNOM, R.TXTNUMINCEPS AS R_TXTNUMINCEPS FROM BDINCAPACIDADES..RADICACIONES AS R " &
                '       " LEFT JOIN BDINCAPACIDADES..EMPLEADO AS E ON E.NUMERO_IDENTIFICACION = R.NUMERO_IDENTIFICACION " &
                '       " LEFT JOIN BDINCAPACIDADES..EMPRESAS AS EMP ON EMP.NIT = R.NIT " &
                '       " LEFT JOIN BDINCAPACIDADES..EPSS AS EP ON EP.EPS = E.CODEPS  " &
                '       " LEFT JOIN BDINCAPACIDADES..AFPS AS AF ON AF.AFP = E.CODAFP " &
                '       " LEFT JOIN BDINCAPACIDADES..ARLS AS AR ON AR.ARL = E.CODARL " &
                '       " LEFT JOIN BDINCAPACIDADES..DIAGNOSTICOS AS D ON R.DIAGNOSTICO = D.DIAGNOSTICO " &
                '       " LEFT JOIN BDINCAPACIDADES..ORIGEN_ENFERMEDADES AS ORE ON ORE.ORIGEN_ENFERMEDAD = R.ORIGEN_ENFERMEDAD " &
                '       " LEFT JOIN BDINCAPACIDADES..TIPOS_CONTINGENCIAS AS TC ON TC.TIPO_CONTINGENCIA = R.TIPO_CONTINGENCIA " &
                '       " LEFT JOIN BDINCAPACIDADES..TIPOS_ATENCION AS TA ON TA.TIPO_ATENCION = R.TIPO_ATENCION " &
                '       " LEFT JOIN BDINCAPACIDADES..TRAMITES AS TR ON TR.TRAMITE = R.TRAMITE "
                'ds = cls.CrearDS(sql)
                '
                'GridView1.DataSource = ds
                'GridView1.DataBind()

                '''''''''''''''''''''''''''''''''''''''

                Me.ReportViewer1.ProcessingMode = Microsoft.Reporting.WebForms.ProcessingMode.Remote
                Me.ReportViewer1.ServerReport.ReportServerUrl = New Uri("http://DESKTOP-I4RJFE2:80/ReportServer")
                Me.ReportViewer1.ServerReport.ReportPath = "~/ReporteDiario.rdl"
                Me.ReportViewer1.ServerReport.Refresh()






            End If







            ' Simula una lista de datos (reemplaza esto con tus datos reales)
            'Dim data As New List(Of Me.reportTable)()
            'data.Add(New Me.reportTable(1, "Juan", 25))
            'data.Add(New Me.reportTable(2, "María", 30))
            'data.Add(New Me.reportTable(3, "Pedro", 22))
            '
            '' Recorre los datos y agrega filas a la tabla
            'For Each item In data
            '    Dim row As New TableRow()
            '    row.Cells.Add(New TableCell() With {.Text = item.ID.ToString()})
            '    row.Cells.Add(New TableCell() With {.Text = item.Nombre})
            '    row.Cells.Add(New TableCell() With {.Text = item.Edad.ToString()})
            '    reportTable.Controls.Add(row)
            'Next
        End If
    End Sub

#Region "Acciones objetos"

    Protected Sub btnGenerar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnGenerar.Click
        Try
            If Me.txtFecGenerar.Text = "" Then
                reportarAdvertencia("Todos los campos deben estar completos.")
            Else
                Dim nit As String
                Dim nombreArchivo As String
                Dim datosCSV As New StringBuilder()

                sql = "SELECT NIT FROM BDINCAPACIDADES..EMPRESAS" &
                                " WHERE CODEMP = '" & Session("empresa") & "'"
                ds = cls.CrearDS(sql)
                nit = ds.Tables(0).Rows(0)("NIT").ToString()

                sql = " SELECT R.NO_RADICACION AS R_NO_RADICACION, R.FECHA_RECEPCION AS R_FECHA_RECEPCION, R.FECRECEMP AS R_FECRECEMP, R.NUMERO_IDENTIFICACION AS R_NUMERO_IDENTIFICACION,
                    E.APELLIDOS_NOMBRES AS E_APELLIDOS_NOMBRES, R.FECHA_INICIO_INCAPACIDAD AS R_FECHA_INICIO_INCAPACIDAD, R.FECHA_FIN_INCAPACIDAD AS R_FECHA_FIN_INCAPACIDAD,
                    R.DIAS_INCAPACIDAD AS R_DIAS_INCAPACIDAD, E.AREA AS E_AREA, E.NO_CARNE AS E_NO_CARNE, E.TELEFONO AS E_TELEFONO, E.CELULAR AS E_CELULAR, EMP.EMPRESA AS EMP_EMPRESA, EP.NOMBRE_EPS AS EP_NOMBRE_EPS,
                    AF.NOMBRE_AFP AS AF_NOMBRE_AFP, AR.NOMBRE_ARL AS AR_NOMBRE_ARL, R.OBSERV AS R_OBSERV, R.TOTAL_DOCUMENTOS_ENTREGADOS AS R_TOTAL_DOCUMENTOS_ENTREGADOS,
                    R.PRORGA AS R_PRORGA, R.DIAGNOSTICO AS R_DIAGNOSTICO, D.DESCRIPCION_DIAGNOSTICO AS D_DESCRIPCION_DIAGNOSTICO, ORE.DESCRIPCION_ORIGEN_ENFERMEDAD AS ORE_DESCRIPCION_ORIGEN_ENFERMEDAD,
                    TC.DESCRIPCION_TIPO_CONTINGENCIA AS TC_DESCRIPCION_TIPO_CONTINGENCIA, TA.DESCRIPCION_TIPO_ATENCION AS TA_DESCRIPCION_TIPO_ATENCION, 
                    TR.DESCRIPCION_TRAMITE AS TR_DESCRIPCION_TRAMITE, R.TXTMEDRM AS R_TXTMEDRM, R.TXTMEDNOM AS R_TXTMEDNOM, R.TXTNUMINCEPS AS R_TXTNUMINCEPS FROM BDINCAPACIDADES..RADICACIONES AS R " &
                       " LEFT JOIN BDINCAPACIDADES..EMPLEADO AS E ON E.NUMERO_IDENTIFICACION = R.NUMERO_IDENTIFICACION " &
                       " LEFT JOIN BDINCAPACIDADES..EMPRESAS AS EMP ON EMP.NIT = R.NIT " &
                       " LEFT JOIN BDINCAPACIDADES..EPSS AS EP ON EP.EPS = E.CODEPS  " &
                       " LEFT JOIN BDINCAPACIDADES..AFPS AS AF ON AF.AFP = E.CODAFP " &
                       " LEFT JOIN BDINCAPACIDADES..ARLS AS AR ON AR.ARL = E.CODARL " &
                       " LEFT JOIN BDINCAPACIDADES..DIAGNOSTICOS AS D ON R.DIAGNOSTICO = D.DIAGNOSTICO " &
                       " LEFT JOIN BDINCAPACIDADES..ORIGEN_ENFERMEDADES AS ORE ON ORE.ORIGEN_ENFERMEDAD = R.ORIGEN_ENFERMEDAD " &
                       " LEFT JOIN BDINCAPACIDADES..TIPOS_CONTINGENCIAS AS TC ON TC.TIPO_CONTINGENCIA = R.TIPO_CONTINGENCIA " &
                       " LEFT JOIN BDINCAPACIDADES..TIPOS_ATENCION AS TA ON TA.TIPO_ATENCION = R.TIPO_ATENCION " &
                       " LEFT JOIN BDINCAPACIDADES..TRAMITES AS TR ON TR.TRAMITE = R.TRAMITE " &
                       " WHERE R.NIT = '" & nit & "' AND " &
                       " R.FECHA_RECEPCION = '" & Me.txtFecGenerar.Text & "'"
                ds = cls.CrearDS(sql)

                'grdConfi.DataSource = ds.Tables(0)
                'grdConfi.DataBind()

                ocultarBloqueGenerador()

                'datosCSV.AppendLine("NO_RADICACION|FECHA_F&F|FECHA_EMPRESA|NUMERO_IDENTIFICACION|APELLIDOS_NOMBRES|FECHA_INICIO|FECHA_FIN|DIAS|AREA|NO_CARNE|TELEFONO|CELULAR|EMPRESA|NOMBRE_EPS|NOMBRE_AFP|NOMBRE_ARL|OBSERVACIONES|DOCUMENTOS_ENTREGADOS|PRORROGA|DIAGNOSTICO|DESCRIPCION_DIAGNOSTICO|ORIGEN_ENFERMEDAD|TIPO_CONTINGENCIA|TIPO_ATENCION|TRAMITE|RM_MEDICO|NOMBRE_MEDICO|NUM_RAD_INCAP_EPS")
                'For Each row As DataRow In ds.Tables(0).Rows
                '    datosCSV.AppendLine($"{row("R_NO_RADICACION").ToString()}|{CDate(row("R_FECHA_RECEPCION").ToString()).ToString("yyyy-MM-dd")}|{CDate(row("R_FECRECEMP").ToString()).ToString("yyyy-MM-dd")}|{row("R_NUMERO_IDENTIFICACION").ToString()}|{row("E_APELLIDOS_NOMBRES").ToString()}|{CDate(row("R_FECHA_INICIO_INCAPACIDAD").ToString()).ToString("yyyy-MM-dd")}|{CDate(row("R_FECHA_FIN_INCAPACIDAD").ToString()).ToString("yyyy-MM-dd")}|{row("R_DIAS_INCAPACIDAD").ToString()}|{row("E_AREA").ToString()}|{row("E_NO_CARNE").ToString()}|{row("E_TELEFONO").ToString()}|{row("E_CELULAR").ToString()}|{row("EMP_EMPRESA").ToString()}|{row("EP_NOMBRE_EPS").ToString()}|{row("AF_NOMBRE_AFP").ToString()}|{row("AR_NOMBRE_ARL").ToString()}|{row("R_OBSERV").ToString()}|{row("R_TOTAL_DOCUMENTOS_ENTREGADOS").ToString()}|{row("R_PRORGA").ToString()}|{row("R_DIAGNOSTICO").ToString()}|{row("D_DESCRIPCION_DIAGNOSTICO").ToString()}|{row("ORE_DESCRIPCION_ORIGEN_ENFERMEDAD").ToString()}|{row("TC_DESCRIPCION_TIPO_CONTINGENCIA").ToString()}|{row("TA_DESCRIPCION_TIPO_ATENCION").ToString()}|{row("TR_DESCRIPCION_TRAMITE").ToString()}|{row("R_TXTMEDRM").ToString()}|{row("R_TXTMEDNOM").ToString()}|{row("R_TXTNUMINCEPS").ToString()}")
                'Next
                '
                'Dim fecha As Date
                'Dim fechaFormateada As String
                '
                'If Date.TryParse(Me.txtFecGenerar.Text, fecha) Then
                '    fechaFormateada = fecha.ToString("yyyyMMdd")
                '    nombreArchivo = "REPORTEINCAPDIARIO" & fechaFormateada & ".csv"
                'Else
                '    nombreArchivo = "REPORTEINCAPDIARIO" & Me.txtFecGenerar.Text & ".csv"
                'End If
                '
                'Response.Clear()
                'Response.ContentType = "text/csv"
                'Response.AddHeader("Content-Disposition", $"attachment; filename={nombreArchivo}")
                '
                'Response.Write(datosCSV.ToString())
                'Response.End()
                '
                'ocultarProcesamientoOk()
                'reportarExito("El archivo fue generado exitosamente.")
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_PageIndexChanging(ByVal sender As Object, ByVal e As GridViewPageEventArgs)
        Try
            'Me.grdConfi.PageIndex = e.NewPageIndex

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub imgbttDescargar_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region

#Region "Funciones usuario"

    Private Sub ocultarBloqueGenerador()
        Try
            Me.cajaGeneradora.Visible = False
        Catch ex As Exception

        End Try
    End Sub



#End Region

#Region "Procesamiento OK"

    Private Sub ocultarProcesamientoOk()
        Try
            Dim maestra As Control
            Dim pagina As Control
            Dim content As Control
            Dim controles As Control
            Dim ocultar As Boolean
            For Each maestra In Page.Controls
                For Each pagina In maestra.Controls
                    For Each content In pagina.Controls
                        If content.ID = "ContentPlaceHolder2" Then
                            For Each tabla In content.Controls
                                For Each filastabla In tabla.Controls
                                    For Each celdasFilas In filastabla.Controls
                                        For Each objetos In celdasFilas.Controls
                                            ocultar = False
                                            If Not objetos.ID Is Nothing Then
                                                If objetos.ID.ToString.Substring(0, 3) = "lbl" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "txt" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "img" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "tbl" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "btn" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "ddl" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 2) = "gv" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 3) = "mvi" Then
                                                    ocultar = True
                                                ElseIf objetos.ID.ToString.Substring(0, 4) = "File" Then
                                                    ocultar = True
                                                End If
                                                If ocultar Then
                                                    objetos.Visible = False
                                                End If
                                            End If
                                        Next
                                    Next
                                Next
                            Next
                        End If
                    Next
                Next
            Next
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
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