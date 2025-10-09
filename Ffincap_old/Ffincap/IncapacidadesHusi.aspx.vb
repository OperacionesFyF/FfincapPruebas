Imports System.ComponentModel.Composition
Imports System.Data.SqlClient
Imports System.Security.Policy
Imports Azure.Core
Imports Azure.Storage
Imports Azure.Storage.Files.Shares
Public Class IncapacidadesHusi
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim dsDos As DataSet
    Dim mdIncap As New ModelIncapacidad
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
#End Region
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                Dim numeroRadicado As String = Session("numRadicado")
                Dim noRadicacion As String = Session("NoRadicacion")
                If Not String.IsNullOrEmpty(numeroRadicado) Then
                    sql = "SELECT NIT FROM empresas WHERE CODEMP ='" & Session("empresa") & "'"
                    ds = cls.CrearDS(sql)
                    If ds IsNot Nothing AndAlso ds.Tables.Count > 0 AndAlso ds.Tables(0).Rows.Count > 0 Then
                        Me.hdfNitSesion.Value = ds.Tables(0).Rows(0).Item("NIT").ToString
                    End If
                    cargardetalle()
                    CargarContabilidad()
                    VerificarValorAprobado()
                    CargarHispagos()
                    panelPagosEps.Visible = True
                End If
            End If
        Catch ex As Exception
            Response.Write("Error en Page_Load: " & ex.Message)
        End Try
    End Sub

#Region "Acciones objetos"
#End Region
#Region "Funciones empleado"
    Private Sub cargarDetalle()
        Try
            ' Usar Session("SecKactus") que es lo que se pasa desde el listado
            Dim secKactus As String = Session("SecKactus")

            If String.IsNullOrEmpty(secKactus) Then
                reportarError("No se recibió el secuencial de Kactus.")
                Exit Sub
            End If

            Dim sql As String = "SELECT * " &
        "FROM " & database & "..HISTORIAL_HUSI h " &
        "LEFT JOIN radicaciones r ON ( " &
        "   (r.no_radicacion = h.secuencial_kactus AND CAST(h.no_identificacion AS varchar(100)) = CAST(r.numero_identificacion AS varchar(100))) " &
        "   OR " &
        "   (r.txtmedtelcto = h.secuencial_kactus AND CAST(h.no_identificacion AS varchar(100)) = CAST(r.numero_identificacion AS varchar(100))) " &
        ") " &
        "WHERE h.SECUENCIAL_KACTUS = '" & secKactus & "' " &
        "ORDER BY " &
        "CASE WHEN TRY_CAST(h.SECUENCIAL_KACTUS AS INT) IS NOT NULL THEN 0 ELSE 1 END, " &
        "TRY_CAST(h.DIAS_RECONOCIDOS AS DECIMAL(18,2)) DESC"

            Dim ds As DataSet = cls.CrearDS(sql)

            If ds Is Nothing OrElse ds.Tables.Count = 0 OrElse ds.Tables(0).Rows.Count = 0 Then
                reportarError("No se encontraron datos para el secuencial: " & secKactus)
                Exit Sub
            End If

            If ds.Tables(0).Rows.Count > 0 Then
                Dim firstRow As DataRow = ds.Tables(0).Rows(0)

                ' Asignar valores a los campos
                txtNumRadicado.Text = GetSafeString(firstRow("NO_RADICACION"))
                txtNumKactus.Text = GetSafeString(firstRow("SECUENCIAL_KACTUS"))
                txtEps.Text = GetSafeString(firstRow("EPS"))
                txtNumIdentificacion.Text = GetSafeString(firstRow("NO_IDENTIFICACION"))
                txtNombre.Text = GetSafeString(firstRow("APELLIDOS_NOMBRES"))
                txtAnoRecepcion.Text = GetSafeString(firstRow("ANO_RECEPCION"))
                txtFecInicia.Text = GetSafeDate(firstRow("FECHA_INICIO_INCAPACIDAD"))
                txtFecFinal.Text = GetSafeDate(firstRow("FECHA_FIN_INCAPACIDAD"))
                txtDiasInc.Text = GetSafeString(firstRow("DIAS_INCAPACIDAD"))
                txtNoIncapacidad.Text = GetSafeString(firstRow("TXTNUMINCEPS"))
                txtTipoIncapacidad.Text = GetSafeString(firstRow("PRORGA"))
                txtContingencia.Text = GetSafeString(firstRow("CONTINGENCIA"))

                Dim valorIncap As Integer = GetSafeInt(firstRow("VALOR_HUSI"))
                Dim valorAjuste As Integer = GetSafeInt(firstRow("VALOR_AJUSTE"))

                txtValIncap.Text = String.Format("{0:n0}", valorIncap)
                txtValAjuste.Text = String.Format("{0:n0}", valorAjuste)
                txtDiasRec.Text = GetSafeInt(firstRow("DIAS_RECONOCIDOS")).ToString()

                ' Calcular total aprobado
                Dim totalAprobado As Integer = 0
                For Each row As DataRow In ds.Tables(0).Rows
                    totalAprobado += GetSafeInt(row("VALOR_APROBADO"))
                Next

                txtValAprobado.Text = String.Format("{0:n0}", totalAprobado)
                txtFecPagoConta.Text = GetSafeString(firstRow("FECHA_PAGO_CONTABILIZACIÓN"))
                txtRCHusi.Text = GetSafeString(firstRow("RC_HUSI"))
                txtTramiteHusi.Text = GetSafeString(firstRow("ESTADO_CARGUE_INICIAL"))
                txtTramiteFyF.Text = GetSafeString(firstRow("ESTADO_INCAPACIDAD"))

                ' Calcular valor contabilidad
                Dim periodoPlanti As String = GetSafeString(firstRow("PERIODO_PLANTILLA"))
                Dim valorContabilidad As Integer

                If Not periodoPlanti.ToUpper().Contains("PLANTILLA") Then
                    ' Usar secKactus en lugar de Session("numRadicado")
                    Dim sqlC As String = "SELECT COALESCE(SUM(TRY_CAST(VALOR AS BIGINT)), 0) AS TOTAL_VALOR " &
                                  "FROM CONTABILIDAD " &
                                  "WHERE SECUENCIAL_INCAPACIDAD = '" & secKactus & "'"
                    Dim dsC As DataSet = cls.CrearDS(sqlC)
                    If dsC IsNot Nothing AndAlso dsC.Tables.Count > 0 AndAlso dsC.Tables(0).Rows.Count > 0 Then
                        valorContabilidad = GetSafeInt(dsC.Tables(0).Rows(0)("TOTAL_VALOR"))
                    End If
                Else
                    valorContabilidad = valorIncap + valorAjuste
                End If

                ' Calcular diferencias
                Dim Difpagado As Integer = totalAprobado - valorContabilidad
                txtDifpagado.Text = String.Format("{0:n0}", Difpagado)

                If Difpagado > 0 Then
                    txtDifpagado.BackColor = Drawing.Color.LightGreen
                ElseIf Difpagado < 0 Then
                    txtDifpagado.BackColor = Drawing.Color.LightCoral
                Else
                    txtDifpagado.BackColor = Drawing.Color.White
                End If

                txtValorContabilida.Text = String.Format("{0:n0}", valorContabilidad)

                Dim valorAplicar As Integer = valorContabilidad - totalAprobado
                txtValorAplicar.Text = String.Format("{0:n0}", valorAplicar)

                If valorAplicar > 0 Then
                    txtValorAplicar.BackColor = Drawing.Color.LightGreen
                ElseIf valorAplicar < 0 Then
                    txtValorAplicar.BackColor = Drawing.Color.LightCoral
                Else
                    txtValorAplicar.BackColor = Drawing.Color.White
                End If

                Dim valorDiferenci As Integer = valorContabilidad - totalAprobado
                txtDifContabilidad.Text = String.Format("{0:n0}", valorDiferenci)
                txtObservacion.Text = GetSafeString(firstRow("OBSERVACIONES"))

                txtNumRadicado.Enabled = False
                txtNumIdentificacion.Enabled = False
            End If

            ' Manejo de múltiples registros (GridView secundario)
            If ds.Tables(0).Rows.Count > 1 Then
                Dim otherRows As New DataTable()
                otherRows.Columns.Add("EPS", GetType(String))
                otherRows.Columns.Add("ANO_RECEPCION", GetType(String))
                otherRows.Columns.Add("NO_RADICACION", GetType(String))
                otherRows.Columns.Add("SECUENCIAL_KACTUS", GetType(String))
                otherRows.Columns.Add("DIAS_RECONOCIDOS", GetType(Integer))
                otherRows.Columns.Add("VALOR_APROBADO", GetType(Decimal))
                otherRows.Columns.Add("FECHA_PAGO_CONTABILIZACIÓN", GetType(String))
                otherRows.Columns.Add("RC_HUSI", GetType(String))
                otherRows.Columns.Add("DIF_VALOR_EPS_HUSI", GetType(Decimal))

                Dim totalDias As Integer = 0
                Dim totalAprobadoOtros As Decimal = 0
                Dim totalDif As Decimal = 0

                For Each row As DataRow In ds.Tables(0).Rows
                    Dim noRadicacion As String = GetSafeString(row("NO_RADICACION"))
                    Dim secuencial As String = GetSafeString(row("SECUENCIAL_KACTUS"))

                    Dim newRow As DataRow = otherRows.NewRow()
                    newRow("EPS") = GetSafeString(row("EPS"))
                    newRow("ANO_RECEPCION") = GetSafeString(row("ANO_RECEPCION"))
                    newRow("NO_RADICACION") = noRadicacion
                    newRow("SECUENCIAL_KACTUS") = secuencial
                    newRow("DIAS_RECONOCIDOS") = GetSafeInt(row("DIAS_RECONOCIDOS"))
                    newRow("VALOR_APROBADO") = GetSafeInt(row("VALOR_APROBADO"))
                    newRow("FECHA_PAGO_CONTABILIZACIÓN") = GetSafeString(row("FECHA_PAGO_CONTABILIZACIÓN"))
                    newRow("RC_HUSI") = GetSafeString(row("RC_HUSI"))

                    Dim valorAprobadoRow As Integer = GetSafeInt(row("VALOR_APROBADO"))
                    Dim difValorEpsHusi As Integer = GetSafeInt(row("DIF_VALOR_EPS_HUSI"))

                    newRow("DIF_VALOR_EPS_HUSI") = difValorEpsHusi

                    totalDias += GetSafeInt(row("DIAS_RECONOCIDOS"))
                    totalAprobadoOtros += valorAprobadoRow
                    totalDif += difValorEpsHusi

                    otherRows.Rows.Add(newRow)
                Next

                If otherRows.Rows.Count > 0 Then
                    ViewState("TotalDias") = totalDias
                    ViewState("TotalAprobado") = totalAprobadoOtros
                    ViewState("TotalDif") = totalDif
                    GridView1.DataSource = otherRows
                    GridView1.DataBind()
                    otrosRadicadosContainer.Visible = True
                Else
                    GridView1.DataSource = Nothing
                    GridView1.DataBind()
                    otrosRadicadosContainer.Visible = False
                End If
            Else
                GridView1.DataSource = Nothing
                GridView1.DataBind()
                otrosRadicadosContainer.Visible = False
            End If

        Catch ex As Exception
            reportarError("Error en cargarDetalle: " & ex.Message)
        End Try
    End Sub
    Protected Sub GridView1_RowDataBound(sender As Object, e As GridViewRowEventArgs) Handles GridView1.RowDataBound
        If e.Row.RowType = DataControlRowType.Footer Then
            e.Row.Cells(3).Text = "TOTALES:"
            e.Row.Cells(4).Text = ViewState("TotalDias").ToString()
            e.Row.Cells(5).Text = String.Format("{0:n0}", ViewState("TotalAprobado"))
            e.Row.Cells(8).Text = String.Format("{0:n0}", ViewState("TotalDif"))
        End If
    End Sub
    Private Sub LimpiarControles()
        txtNumRadicado.Text = ""
        txtNumKactus.Text = ""
        txtEps.Text = ""
        txtNumIdentificacion.Text = ""
        txtNombre.Text = ""
        txtAnoRecepcion.Text = ""
        txtFecInicia.Text = ""
        txtFecFinal.Text = ""
        txtDiasInc.Text = ""
        txtNoIncapacidad.Text = ""
        txtTipoIncapacidad.Text = ""
        txtContingencia.Text = ""
        txtValIncap.Text = ""
        txtValAjuste.Text = ""
        txtDiasRec.Text = ""
        txtValAprobado.Text = ""
        txtFecPagoConta.Text = ""
        txtRCHusi.Text = ""
        txtDifpagado.Text = ""
        txtTramiteHusi.Text = ""
        txtTramiteFyF.Text = ""
        txtObservacion.Text = ""
    End Sub
    Private Sub CargarContabilidad()
        Dim sql As String = "SELECT * FROM CONTABILIDAD WHERE SECUENCIAL_INCAPACIDAD = '" & Session("numRadicado") & "' ORDER BY FECHA_ACUMULA ASC"
        Dim ds As DataSet = cls.CrearDS(sql)
        gvContabilidad.DataSource = ds
        gvContabilidad.DataBind()
    End Sub
    Private Sub CargarHispagos()
        Try
            ' Obtener el identificador desde la Session o desde txtNumRadicado
            Dim secuencialKactus As String = Session("numRadicado")
            Dim noRadicacion As String = txtNumRadicado.Text

            ' Intentar buscar primero con el secuencial de Kactus
            Dim sqlRadicaciones As String = ""

            ' Si tenemos el número de radicación (NO_RADICACION), buscar por ese campo
            If Not String.IsNullOrEmpty(noRadicacion) Then
                sqlRadicaciones = "SELECT numrad FROM RADICACIONES WHERE no_radicacion = '" & noRadicacion & "' AND ESTADO_INCAPACIDAD NOT IN (6, 8)"
                ' Si no, buscar por txtmedtelcto (SECUENCIAL_KACTUS)
            ElseIf Not String.IsNullOrEmpty(secuencialKactus) Then
                sqlRadicaciones = "SELECT numrad FROM RADICACIONES WHERE txtmedtelcto = '" & secuencialKactus & "' AND ESTADO_INCAPACIDAD NOT IN (6, 8)"
            Else
                reportarError("No se ha recibido el número de radicación ni el secuencial.")
                Exit Sub
            End If

            Dim dsRadicaciones As DataSet = cls.CrearDS(sqlRadicaciones)

            If dsRadicaciones IsNot Nothing AndAlso dsRadicaciones.Tables.Count > 0 AndAlso dsRadicaciones.Tables(0).Rows.Count > 0 Then
                Dim numrad As String = dsRadicaciones.Tables(0).Rows(0)("numrad").ToString()

                ' Buscar primero en HISPAGOS
                Dim sqlRtaEps As String = "SELECT * FROM HISPAGOS WHERE numrad = '" & numrad & "'"
                Dim dsRtaEps As DataSet = cls.CrearDS(sqlRtaEps)

                ' Si no hay datos en HISPAGOS o valapr = 0, buscar en RTAEPS
                If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 AndAlso dsRtaEps.Tables(0).Rows.Count > 0 Then
                    Dim valAprobado As Decimal = 0
                    If Not IsDBNull(dsRtaEps.Tables(0).Rows(0)("valapr")) Then
                        valAprobado = Convert.ToDecimal(dsRtaEps.Tables(0).Rows(0)("valapr"))
                    End If

                    If valAprobado = 0 Then
                        sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                        dsRtaEps = cls.CrearDS(sqlRtaEps)
                    End If
                Else
                    ' Si no hay registros en HISPAGOS, buscar en RTAEPS
                    sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                    dsRtaEps = cls.CrearDS(sqlRtaEps)
                End If

                ' Vincular datos al GridView
                If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 Then
                    gvhispagos.DataSource = dsRtaEps.Tables(0)
                    gvhispagos.DataBind()
                End If
            Else
                ' Si no encuentra por NO_RADICACION ni por txtmedtelcto, intentar buscar por ambos
                If Not String.IsNullOrEmpty(secuencialKactus) Then
                    sqlRadicaciones = "SELECT numrad FROM RADICACIONES WHERE (no_radicacion = '" & secuencialKactus & "' OR txtmedtelcto = '" & secuencialKactus & "') AND ESTADO_INCAPACIDAD NOT IN (6, 8)"
                    dsRadicaciones = cls.CrearDS(sqlRadicaciones)

                    If dsRadicaciones IsNot Nothing AndAlso dsRadicaciones.Tables.Count > 0 AndAlso dsRadicaciones.Tables(0).Rows.Count > 0 Then
                        Dim numrad As String = dsRadicaciones.Tables(0).Rows(0)("numrad").ToString()

                        Dim sqlRtaEps As String = "SELECT * FROM HISPAGOS WHERE numrad = '" & numrad & "'"
                        Dim dsRtaEps As DataSet = cls.CrearDS(sqlRtaEps)

                        If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 AndAlso dsRtaEps.Tables(0).Rows.Count > 0 Then
                            Dim valAprobado As Decimal = 0
                            If Not IsDBNull(dsRtaEps.Tables(0).Rows(0)("valapr")) Then
                                valAprobado = Convert.ToDecimal(dsRtaEps.Tables(0).Rows(0)("valapr"))
                            End If

                            If valAprobado = 0 Then
                                sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                                dsRtaEps = cls.CrearDS(sqlRtaEps)
                            End If
                        Else
                            sqlRtaEps = "SELECT * FROM RTAEPS WHERE numrad = '" & numrad & "'"
                            dsRtaEps = cls.CrearDS(sqlRtaEps)
                        End If

                        If dsRtaEps IsNot Nothing AndAlso dsRtaEps.Tables.Count > 0 Then
                            gvhispagos.DataSource = dsRtaEps.Tables(0)
                            gvhispagos.DataBind()
                        End If
                    Else
                        reportarError("No se encontró el registro en RADICACIONES con el identificador: " & secuencialKactus)
                    End If
                End If
            End If

        Catch ex As Exception
            reportarError("Error al cargar datos de pagos: " & ex.Message)
        End Try
    End Sub
    Private Sub VerificarValorAprobado()
        Dim valorIncapacidad As Decimal
        Dim valorAprobado As Decimal
        If Decimal.TryParse(txtValIncap.Text.Replace(",", "").Replace("$", "").Trim(), valorIncapacidad) AndAlso
       Decimal.TryParse(txtValAprobado.Text.Replace(",", "").Replace("$", "").Trim(), valorAprobado) Then
            If valorAprobado < (valorIncapacidad / 2) Then
                txtValAprobado.ForeColor = Drawing.Color.Red
            Else
                txtValAprobado.ForeColor = Drawing.Color.Black
            End If
        End If
    End Sub
    Protected Sub btnRegresar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnRegresar.Click
        Try
            Response.Redirect(Request.UrlReferrer.ToString())
        Catch ex As Exception
            reportarError("No se pudo regresar a la página anterior: " & ex.Message)
        End Try
    End Sub
    Protected Sub btnDescargarPDF_Click(sender As Object, e As EventArgs)
        Try
            Dim nit As String = Me.hdfNitSesion.Value
            Dim numIdentificacion As String = Me.txtNumIdentificacion.Text
            Dim numRadicado As String = Me.txtNumRadicado.Text & ".pdf"
            Dim connectionString As String = "DefaultEndpointsProtocol=https;AccountName=servidorarchivoforero;AccountKey=TKR29atB6eStFyi5m1EGd1qzTFJ34520P7FEnvd57ULbWVItiluCIf+kUv/VzzGchOe0DYVzGgDv6OnnbpC7Fw==;EndpointSuffix=core.windows.net"
            Dim shareName As String = "soportes"
            Dim shareClient As New ShareClient(connectionString, shareName)
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(nit & "/" & numIdentificacion)
            Dim fileClient As ShareFileClient = directoryClient.GetFileClient(numRadicado)
            If fileClient.Exists() Then
                Dim downloadResponse = fileClient.Download()
                Response.Clear()
                Response.ContentType = "application/pdf"
                Response.AddHeader("Content-Disposition", "attachment; filename=" & numRadicado)
                Using stream As IO.Stream = downloadResponse.Value.Content
                    stream.CopyTo(Response.OutputStream)
                End Using
                Response.Flush()
                Response.End()
            Else
                ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('El archivo PDF no se encontró en Azure0');", True)
            End If
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "alert", "alert('Ocurrió un error al descargar el PDF: " & ex.Message.Replace("'", "\'") & "');", True)
        End Try
    End Sub
    Private totalCantidad As Integer = 0
    Private totalValor As Decimal = 0
    Protected Sub gvContabilidad_RowDataBound(sender As Object, e As GridViewRowEventArgs)
        If e.Row.RowType = DataControlRowType.DataRow Then
            totalCantidad += Convert.ToInt32(DataBinder.Eval(e.Row.DataItem, "CANTIDAD"))
            totalValor += Convert.ToDecimal(DataBinder.Eval(e.Row.DataItem, "VALOR"))
        ElseIf e.Row.RowType = DataControlRowType.Footer Then
            e.Row.Cells(1).Text = "TOTALES:"
            e.Row.Cells(2).Text = totalCantidad.ToString()
            e.Row.Cells(3).Text = totalValor.ToString("C")
            e.Row.Cells(1).HorizontalAlign = HorizontalAlign.Right
            e.Row.Font.Bold = True
        End If
    End Sub
    Private Function GetSafeString(obj As Object) As String
        If obj Is Nothing OrElse IsDBNull(obj) Then Return String.Empty
        Return obj.ToString()
    End Function
    Private Function GetSafeInt(obj As Object) As Long
        If obj Is Nothing OrElse IsDBNull(obj) Then Return 0

        Dim str As String = obj.ToString().Trim()
        If str = "" Then Return 0

        ' Quitar separadores de miles y normalizar comas/puntos
        str = str.Replace(".", "").Replace(",", "")

        Dim result As Long
        If Long.TryParse(str, result) Then
            Return result
        End If

        Return 0
    End Function



    Private Function GetSafeDate(obj As Object) As String
        If obj Is Nothing OrElse IsDBNull(obj) Then Return ""
        Dim dt As Date
        If Date.TryParse(obj.ToString(), dt) Then
            Return dt.ToString("yyyy-MM-dd")
        Else
            Return ""
        End If
    End Function
#End Region
#Region "Procesamiento OK"
    Private Sub ocultarProcesamientoOk()
        Try
            Dim content As Control = Page.FindControl("ContentPlaceHolder2")
            If content IsNot Nothing Then
                ProcesarControles(content)
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Private Sub ProcesarControles(parent As Control)
        For Each ctrl As Control In parent.Controls
            If TypeOf ctrl Is GridView Then
                Dim gv As GridView = CType(ctrl, GridView)
                For Each fila As GridViewRow In gv.Rows
                    For Each cell As TableCell In fila.Cells
                        ProcesarControles(cell)
                    Next
                Next
            Else
                OcultarSiCorresponde(ctrl)
                If ctrl.HasControls() Then
                    ProcesarControles(ctrl)
                End If
            End If
        Next
    End Sub

    Private Sub OcultarSiCorresponde(objetos As Control)
        Dim ocultar As Boolean = False
        If Not objetos.ID Is Nothing Then
            Dim prefix As String = objetos.ID.ToString()
            If prefix.Length >= 3 Then
                prefix = prefix.Substring(0, 3)
            ElseIf prefix.Length >= 2 Then
                prefix = prefix.Substring(0, 2)
            Else
                prefix = ""
            End If
            If prefix = "lbl" OrElse prefix = "txt" OrElse prefix = "img" OrElse prefix = "tbl" OrElse prefix = "btn" OrElse prefix = "ddl" OrElse prefix = "mvi" Then
                ocultar = True
            ElseIf prefix.Length >= 2 AndAlso prefix = "gv" Then
                ocultar = True
            ElseIf objetos.ID.ToString().StartsWith("check") OrElse objetos.ID.ToString().StartsWith("scroll") Then
                ocultar = True
            End If

            If ocultar Then objetos.Visible = False
        End If
    End Sub
    Private Sub ocultarMensajes()
        Try
            Me.lblError.Text = ""
            Me.lblError.Visible = False
            Me.imgError.Visible = False
            Me.lblAdvertencia.Text = ""
            Me.lblAdvertencia.Visible = False
            Me.imgAdvertencia.Visible = False
            Me.lblExito.Text = ""
            Me.lblExito.Visible = False
            Me.imgExito.Visible = False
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