Imports System.Data.SqlClient
Imports System.Globalization
Imports System.IO
Imports System.Web.UI
Imports DocumentFormat.OpenXml.Wordprocessing
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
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


    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim btn As ImageButton = CType(sender, ImageButton)
            Dim row As GridViewRow = CType(btn.NamingContainer, GridViewRow)

            Dim noIdentificacion As String = row.Cells(2).Text.Trim()
            Dim fechaInicio As DateTime
            Dim fechaFin As DateTime

            Dim formatos() As String = {"dd/MM/yyyy", "MM/dd/yyyy", "yyyy-MM-dd", "dd-MM-yyyy", "yyyy/MM/dd"}

            Dim textoInicio As String = row.Cells(4).Text.Trim()
            Dim textoFin As String = row.Cells(5).Text.Trim()

            If Not DateTime.TryParseExact(textoInicio, formatos, Globalization.CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, fechaInicio) Then
                Throw New Exception("Formato de fecha inválido en FECHA_INICIO_INCAPACIDAD: " & textoInicio)
            End If

            If Not DateTime.TryParseExact(textoFin, formatos, Globalization.CultureInfo.InvariantCulture, Globalization.DateTimeStyles.None, fechaFin) Then
                Throw New Exception("Formato de fecha inválido en FECHA_FIN_INCAPACIDAD: " & textoFin)
            End If

            Dim noRadicacion As String = row.Cells(0).Text.Trim()

            Dim existe As Boolean = False
            Dim queryExiste As String = "
            SELECT COUNT(*) FROM HISTORIAL_HUSI 
            WHERE NO_IDENTIFICACION = @NO_IDENTIFICACION 
            AND FECHA_INICIO_INCAPACIDAD = @FECHA_INICIO 
            AND FECHA_FIN_INCAPACIDAD = @FECHA_FIN
            AND NO_RADICACION = @NO_RADICACION"

            Using cn As New SqlConnection("server=gestionincapacidadesdb.database.windows.net;User Id=gestiondb;Password=r9#A6vp4;Initial Catalog=bdincapacidades_test_pruebasqa")
                cn.Open()

                ' --- Verificar si ya existe ---
                Using cmdExiste As New SqlCommand(queryExiste, cn)
                    cmdExiste.Parameters.Add("@NO_IDENTIFICACION", SqlDbType.VarChar).Value = noIdentificacion
                    cmdExiste.Parameters.Add("@FECHA_INICIO", SqlDbType.DateTime).Value = fechaInicio
                    cmdExiste.Parameters.Add("@FECHA_FIN", SqlDbType.DateTime).Value = fechaFin
                    cmdExiste.Parameters.Add("@NO_RADICACION", SqlDbType.VarChar).Value = noRadicacion
                    existe = Convert.ToInt32(cmdExiste.ExecuteScalar()) > 0
                End Using

                If Not existe Then
                    ' --- Buscar el registro en HISTORIAL_HUSI_NOENCONTRADAS ---
                    Dim querySelect As String = "
                    SELECT TOP 1 * 
                    FROM HISTORIAL_HUSI_NOENCONTRADAS 
                    WHERE NO_IDENTIFICACION = @NO_IDENTIFICACION 
                    AND FECHA_INICIO_INCAPACIDAD = @FECHA_INICIO 
                    AND FECHA_FIN_INCAPACIDAD = @FECHA_FIN"
                    Dim dt As New DataTable()
                    Using da As New SqlDataAdapter(querySelect, cn)
                        da.SelectCommand.Parameters.AddWithValue("@NO_IDENTIFICACION", noIdentificacion)
                        da.SelectCommand.Parameters.AddWithValue("@FECHA_INICIO", fechaInicio)
                        da.SelectCommand.Parameters.AddWithValue("@FECHA_FIN", fechaFin)
                        da.Fill(dt)
                    End Using

                    If dt.Rows.Count > 0 Then
                        Dim dr As DataRow = dt.Rows(0)

                        ' --- Obtener FECHA_ACUMULA desde HISTORIAL_HUSI original ---
                        Dim sqlFecha As String = "
                        SELECT TOP 1 FECHA_ACUMULA 
                        FROM HISTORIAL_HUSI 
                        WHERE NO_IDENTIFICACION = @NO_IDENTIFICACION 
                        AND FECHA_INICIO_INCAPACIDAD = @FECHA_INICIO 
                        AND FECHA_FIN_INCAPACIDAD = @FECHA_FIN"
                        Dim fechaAcumula As Object = Nothing
                        Using cmdFecha As New SqlCommand(sqlFecha, cn)
                            cmdFecha.Parameters.AddWithValue("@NO_IDENTIFICACION", noIdentificacion)
                            cmdFecha.Parameters.AddWithValue("@FECHA_INICIO", fechaInicio)
                            cmdFecha.Parameters.AddWithValue("@FECHA_FIN", fechaFin)
                            cmdFecha.Parameters.AddWithValue("@NO_RADICACION", noRadicacion)
                            fechaAcumula = cmdFecha.ExecuteScalar()
                        End Using
                        If fechaAcumula Is Nothing OrElse IsDBNull(fechaAcumula) Then
                            fechaAcumula = DBNull.Value
                        End If

                        ' --- Si contiene DOBLE PAGO_EPS_ARL, cambiar estado ---
                        Dim estadoFinal As String = If(dr("OBSERVACIONES").ToString().ToUpper().Contains("DOBLE PAGO_EPS_ARL"),
                                                   "DP", dr("ESTADO_FINAL_PROCESO").ToString())

                        ' --- Insertar en HISTORIAL_HUSI ---
                        Dim queryInsert As String = "
                        INSERT INTO HISTORIAL_HUSI
                        (EPS, ANO_RECEPCION, NO_RADICACION, SECUENCIAL_KACTUS, NO_IDENTIFICACION, 
                         APELLIDOS_NOMBRES, FECHA_INICIO_INCAPACIDAD, FECHA_FIN_INCAPACIDAD, 
                         DIAS_INCAPACIDAD, NO_INCAPACIDAD, TIPO_INCAPACIDAD, CONTINGENCIA, 
                         VALOR_HUSI, VALOR_AJUSTE, DIAS_RECONOCIDOS, VALOR_APROBADO, 
                         FECHA_PAGO_CONTABILIZACIÓN, RC_HUSI, DIF_VALOR_EPS_HUSI, 
                         VALOR_DIFERENCIA_EPS_CONTABILIDAD, ESTADO_FINAL_PROCESO, 
                         ESTADO_CARGUE_INICIAL, PERIODO_PLANTILLA, OBSERVACIONES, 
                         NIT, VALOR_CONTABILIDAD, DIAS_CONTABILIDAD, 
                         DIFERENCIA_HUSI_CONTABILIDAD, FECHA_ACUMULA, 
                         FECHA_AJUSTE_CONTABILIDAD, ORIGEN)
                        VALUES
                        (@EPS, @ANO_RECEPCION, @NO_RADICACION, @SECUENCIAL_KACTUS, @NO_IDENTIFICACION, 
                         @APELLIDOS_NOMBRES, @FECHA_INICIO_INCAPACIDAD, @FECHA_FIN_INCAPACIDAD, 
                         @DIAS_INCAPACIDAD, @NO_INCAPACIDAD, @TIPO_INCAPACIDAD, @CONTINGENCIA, 
                         @VALOR_HUSI, @VALOR_AJUSTE, @DIAS_RECONOCIDOS, @VALOR_APROBADO, 
                         @FECHA_PAGO_CONTABILIZACIÓN, @RC_HUSI, @DIF_VALOR_EPS_HUSI, 
                         @VALOR_DIFERENCIA_EPS_CONTABILIDAD, @ESTADO_FINAL_PROCESO, 
                         @ESTADO_CARGUE_INICIAL, @PERIODO_PLANTILLA, @OBSERVACIONES, 
                         @NIT, @VALOR_CONTABILIDAD, @DIAS_CONTABILIDAD, 
                         @DIFERENCIA_HUSI_CONTABILIDAD, @FECHA_ACUMULA, 
                         @FECHA_AJUSTE_CONTABILIDAD, @ORIGEN)"
                        Using cmdInsert As New SqlCommand(queryInsert, cn)
                            cmdInsert.Parameters.AddWithValue("@EPS", dr("EPS"))
                            cmdInsert.Parameters.AddWithValue("@ANO_RECEPCION", dr("ANO_RECEPCION"))
                            cmdInsert.Parameters.AddWithValue("@NO_RADICACION", dr("NO_RADICACION"))
                            cmdInsert.Parameters.AddWithValue("@SECUENCIAL_KACTUS", If(IsDBNull(dr("SECUENCIAL_KACTUS")) OrElse String.IsNullOrWhiteSpace(dr("SECUENCIAL_KACTUS").ToString()), DBNull.Value, dr("SECUENCIAL_KACTUS")))
                            cmdInsert.Parameters.AddWithValue("@NO_IDENTIFICACION", dr("NO_IDENTIFICACION"))
                            cmdInsert.Parameters.AddWithValue("@APELLIDOS_NOMBRES", dr("APELLIDOS_NOMBRES"))
                            cmdInsert.Parameters.AddWithValue("@FECHA_INICIO_INCAPACIDAD", dr("FECHA_INICIO_INCAPACIDAD"))
                            cmdInsert.Parameters.AddWithValue("@FECHA_FIN_INCAPACIDAD", dr("FECHA_FIN_INCAPACIDAD"))
                            cmdInsert.Parameters.AddWithValue("@DIAS_INCAPACIDAD", dr("DIAS_INCAPACIDAD"))
                            cmdInsert.Parameters.AddWithValue("@NO_INCAPACIDAD", DBNull.Value)
                            cmdInsert.Parameters.AddWithValue("@TIPO_INCAPACIDAD", dr("TIPO_INCAPACIDAD"))
                            cmdInsert.Parameters.AddWithValue("@CONTINGENCIA", dr("CONTINGENCIA"))
                            cmdInsert.Parameters.AddWithValue("@VALOR_HUSI", 0)
                            cmdInsert.Parameters.AddWithValue("@VALOR_AJUSTE", 0)
                            cmdInsert.Parameters.AddWithValue("@DIAS_RECONOCIDOS", dr("DIAS_RECONOCIDOS"))
                            cmdInsert.Parameters.AddWithValue("@VALOR_APROBADO", dr("VALOR_APROBADO"))
                            cmdInsert.Parameters.AddWithValue("@FECHA_PAGO_CONTABILIZACIÓN", dr("FECHA_PAGO_CONTABILIZACIÓN"))
                            cmdInsert.Parameters.AddWithValue("@RC_HUSI", dr("RC_HUSI"))
                            cmdInsert.Parameters.AddWithValue("@DIF_VALOR_EPS_HUSI", dr("DIF_VALOR_EPS_HUSI"))
                            cmdInsert.Parameters.AddWithValue("@VALOR_DIFERENCIA_EPS_CONTABILIDAD", DBNull.Value)
                            cmdInsert.Parameters.AddWithValue("@ESTADO_FINAL_PROCESO", estadoFinal)
                            cmdInsert.Parameters.AddWithValue("@ESTADO_CARGUE_INICIAL", dr("ESTADO_CARGUE_INICIAL"))
                            cmdInsert.Parameters.AddWithValue("@PERIODO_PLANTILLA", dr("PERIODO_PLANTILLA"))
                            cmdInsert.Parameters.AddWithValue("@OBSERVACIONES", dr("OBSERVACIONES"))
                            cmdInsert.Parameters.AddWithValue("@NIT", dr("NIT"))
                            cmdInsert.Parameters.AddWithValue("@VALOR_CONTABILIDAD", 0)
                            cmdInsert.Parameters.AddWithValue("@DIAS_CONTABILIDAD", 0)
                            cmdInsert.Parameters.AddWithValue("@DIFERENCIA_HUSI_CONTABILIDAD", DBNull.Value)
                            cmdInsert.Parameters.AddWithValue("@FECHA_ACUMULA", fechaAcumula)
                            cmdInsert.Parameters.AddWithValue("@FECHA_AJUSTE_CONTABILIDAD", DBNull.Value)
                            cmdInsert.Parameters.AddWithValue("@ORIGEN", DBNull.Value)
                            cmdInsert.ExecuteNonQuery()
                        End Using

                        ' --- Eliminar de no encontradas ---
                        Dim queryDelete As String = "
                        DELETE FROM HISTORIAL_HUSI_NOENCONTRADAS
                        WHERE NO_IDENTIFICACION = @NO_IDENTIFICACION
                        AND FECHA_INICIO_INCAPACIDAD = @FECHA_INICIO
                        AND FECHA_FIN_INCAPACIDAD = @FECHA_FIN"
                        Using cmdDelete As New SqlCommand(queryDelete, cn)
                            cmdDelete.Parameters.AddWithValue("@NO_IDENTIFICACION", noIdentificacion)
                            cmdDelete.Parameters.AddWithValue("@FECHA_INICIO", fechaInicio)
                            cmdDelete.Parameters.AddWithValue("@FECHA_FIN", fechaFin)
                            cmdDelete.ExecuteNonQuery()
                        End Using

                        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "ok", "alert('Registro insertado correctamente en HISTORIAL_HUSI y eliminado de HISTORIAL_HUSI_NOENCONTRADAS');", True)
                    Else
                        ScriptManager.RegisterStartupScript(Me, Me.GetType(), "no", "alert('No se encontró el registro en HISTORIAL_HUSI_NOENCONTRADAS');", True)
                    End If
                Else
                    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "existe", "alert('El registro ya existe en HISTORIAL_HUSI');", True)
                End If
            End Using
        Catch ex As Exception
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "err", "alert('Error: " & ex.Message.Replace("'", "") & "');", True)
        End Try
    End Sub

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