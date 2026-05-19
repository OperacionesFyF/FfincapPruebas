Imports System.Data.SqlClient

Public Class ListadoRecibosCaja

    Inherits System.Web.UI.Page

#Region "Propiedades Forma"

    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
    Dim database As String = ConfigurationManager.ConnectionStrings("database").ConnectionString
    Dim connectionString As String = ConfigurationManager.ConnectionStrings("sqlstr").ConnectionString

#End Region

#Region "Acciones Forma"

    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            inicializarAdvertencia()
            inicializarError()
            inicializarExito()
            If Not IsPostBack Then
                cargarListado()
                CargarNI()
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
            cargarBusqueda()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub CargarNI()
        Try
            Using con As New SqlConnection(connectionString)
                Dim sql As String = "SELECT EMPRESA, NIT " &
                               "FROM " & database & "..EMPRESAS"

                Dim cmd As New SqlCommand(sql, con)
                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()
                ddlEMPRESA.DataSource = reader
                ddlEMPRESA.DataTextField = "EMPRESA"   ' Muestra nombre
                ddlEMPRESA.DataValueField = "NIT"       ' Valor = NIT para búsqueda
                ddlEMPRESA.DataBind()
                reader.Close()
            End Using
            ddlEMPRESA.Items.Insert(0, New ListItem("--Seleccionar Empresa--", ""))
        Catch ex As Exception
            reportarError("Error al cargar Empresas: " & ex.Message)
        End Try
    End Sub

    Protected Sub imgbttDetalleSeleccion_Click(ByVal sender As Object, ByVal e As ImageClickEventArgs)
        Try
            Dim lbttEditar As ImageButton = sender
            Dim celda As TableCell = lbttEditar.Parent
            Dim filaSeleccionar As GridViewRow = celda.Parent
            Dim tipo As String = grdConfi.DataKeys(filaSeleccionar.RowIndex).Values(0)
            Session("tipo") = tipo
            Response.Redirect("~/RegistrarRechazos.aspx", False)
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    ''' <summary>
    ''' Consulta HISPAGOS para determinar el estado de pago de un recibo.
    ''' Reglas:
    '''   - Sin resultados                          → "Pendiente"
    '''   - Todos los registros con estado_inc = 14 → "Sin cargar"
    '''   - SUM(VALAPR) = VALOR_PAGADO y algún estado ≠ 14 → "Completo"
    '''   - SUM(VALAPR) = VALOR_PAGADO pero hay estado = 14 → "Incompleto"
    '''   - SUM(VALAPR) ≠ VALOR_PAGADO              → "Pendiente"
    ''' </summary>
    Public Function ObtenerEstadoHisPagos(ByVal nit As String, ByVal reciboCaja As String, ByVal valorPagado As Decimal) As String
        Try
            Using con As New SqlConnection(connectionString)
                Dim query As String =
                    "SELECT R.ESTADO_INCAPACIDAD, H.VALAPR " &
                    "FROM " & database & "..HISPAGOS H " &
                    "LEFT JOIN " & database & "..RADICACIONES R ON H.NUMRAD = R.NUMRAD " &
                    "WHERE R.NIT = @NIT AND H.NUMCOMPAG = @NUMCOMPAG"

                Dim cmd As New SqlCommand(query, con)
                cmd.Parameters.AddWithValue("@NIT", nit)
                cmd.Parameters.AddWithValue("@NUMCOMPAG", reciboCaja)

                con.Open()
                Dim reader As SqlDataReader = cmd.ExecuteReader()

                Dim totalValapr As Decimal = 0
                Dim totalRegistros As Integer = 0
                Dim registrosEstado14 As Integer = 0

                While reader.Read()
                    totalRegistros += 1
                    Dim valapr As Decimal = 0
                    If Not IsDBNull(reader("VALAPR")) Then
                        valapr = Convert.ToDecimal(reader("VALAPR"))
                    End If
                    totalValapr += valapr

                    Dim estado As String = ""
                    If Not IsDBNull(reader("ESTADO_INCAPACIDAD")) Then
                        estado = reader("ESTADO_INCAPACIDAD").ToString().Trim()
                    End If
                    If estado = "14" Then
                        registrosEstado14 += 1
                    End If
                End While
                reader.Close()

                ' Sin resultados en HISPAGOS
                If totalRegistros = 0 Then
                    Return "Pendiente"
                End If

                ' Todos con estado 14
                If registrosEstado14 = totalRegistros Then
                    Return "Sin cargar"
                End If

                ' Comparar suma con valor pagado
                If totalValapr = valorPagado Then
                    If registrosEstado14 > 0 Then
                        Return "Incompleto"   ' Coincide el valor pero hay estados 14
                    Else
                        Return "Completo"     ' Coincide el valor y ningún estado 14
                    End If
                End If

                Return "Pendiente"
            End Using
        Catch ex As Exception
            Return "Error: " & ex.Message
        End Try
    End Function

    ''' <summary>
    ''' Devuelve el color CSS asociado al estado para resaltar la celda.
    ''' </summary>
    Public Function ColorEstado(ByVal estado As String) As String
        Select Case estado
            Case "Completo" : Return "#d4edda"   ' verde claro
            Case "Incompleto" : Return "#fff3cd"   ' amarillo
            Case "Sin cargar" : Return "#f8d7da"   ' rojo claro
            Case Else : Return "#e2e3e5"   ' gris (Pendiente / Error)
        End Select
    End Function

    ''' <summary>
    ''' Evento RowDataBound: evalúa estado de cada fila y colorea la celda de estado.
    ''' </summary>
    Protected Sub grdConfi_RowDataBound(ByVal sender As Object, ByVal e As GridViewRowEventArgs)
        If e.Row.RowType = DataControlRowType.DataRow Then
            Try
                ' Obtener valores de la fila
                Dim drv As DataRowView = TryCast(e.Row.DataItem, DataRowView)
                If drv Is Nothing Then Return

                Dim nit As String = ""
                If Not IsDBNull(drv("NIT")) Then nit = drv("NIT").ToString().Trim()

                Dim reciboCaja As String = ""
                If Not IsDBNull(drv("RECIBO_CAJA")) Then reciboCaja = drv("RECIBO_CAJA").ToString().Trim()

                Dim valorPagado As Decimal = 0
                If Not IsDBNull(drv("VALOR_PAGADO")) Then
                    valorPagado = Convert.ToDecimal(drv("VALOR_PAGADO"))
                End If

                ' Calcular estado
                Dim estado As String = ObtenerEstadoHisPagos(nit, reciboCaja, valorPagado)

                ' La columna "Estado Pago" es un TemplateField — buscar el Label dentro
                Dim lblEstado As Label = TryCast(e.Row.FindControl("lblEstadoPago"), Label)
                If lblEstado IsNot Nothing Then
                    lblEstado.Text = estado
                    lblEstado.BackColor = System.Drawing.ColorTranslator.FromHtml(ColorEstado(estado))
                End If
            Catch ex As Exception
                ' Silencioso para no interrumpir el render del grid
            End Try
        End If
    End Sub

#End Region

#Region "Funciones usuario"

    Private Sub cargarListado()
        Try
            sql = "SELECT *" &
            " FROM " & database & "..caja"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen Tipos de rechazos registrados.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub cargarBusqueda()
        Try
            sql = "SELECT *" &
            " FROM " & database & "..caja" &
            " WHERE " &
            " RECIBO_CAJA LIKE '%" & Me.txtBusqueda.Text.Trim().ToUpper() & "%'" &
            " AND NIT = '" & ddlEMPRESA.SelectedValue & "'" &
            " AND FECHA_PAGO = '" & txtBusFecIni.Text & "'"
            ds = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existe ningún tipo de identificación que cumpla las condiciones de búsqueda.")
            End If
            Me.grdConfi.DataSource = ds
            Me.grdConfi.DataBind()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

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