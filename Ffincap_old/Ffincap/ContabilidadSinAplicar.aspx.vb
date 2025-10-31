Imports DocumentFormat.OpenXml.Wordprocessing
Imports OfficeOpenXml.FormulaParsing.Excel.Functions
Imports System.Globalization
Imports System.IO
Imports System.Web.UI
Public Class ContabilidadSinAplicar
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
                cargarListado()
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

            If txtBusNumRad.Text.Trim() <> "" OrElse
           txtBusNumIdent.Text.Trim() <> "" OrElse
           txtBusFecIni.Text.Trim() <> "" OrElse
           txtBusFecFF.Text.Trim() <> "" Then

                cargarBusqueda()
            Else
                cargarListado()
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_RowEditing(ByVal sender As Object, ByVal e As GridViewEditEventArgs)
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()

            Me.grdConfi.EditIndex = e.NewEditIndex

            If txtBusNumRad.Text.Trim() <> "" OrElse
               txtBusNumIdent.Text.Trim() <> "" OrElse
               txtBusFecIni.Text.Trim() <> "" OrElse
               txtBusFecFF.Text.Trim() <> "" Then
                cargarBusqueda()
            Else
                cargarListado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_RowCancelingEdit(ByVal sender As Object, ByVal e As GridViewCancelEditEventArgs)
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()

            Me.grdConfi.EditIndex = -1

            If txtBusNumRad.Text.Trim() <> "" OrElse
               txtBusNumIdent.Text.Trim() <> "" OrElse
               txtBusFecIni.Text.Trim() <> "" OrElse
               txtBusFecFF.Text.Trim() <> "" Then
                cargarBusqueda()
            Else
                cargarListado()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Protected Sub grdConfi_RowUpdating(ByVal sender As Object, ByVal e As GridViewUpdateEventArgs)
        Try
            inicializarError()
            inicializarAdvertencia()
            inicializarExito()

            Dim row As GridViewRow = grdConfi.Rows(e.RowIndex)
            Dim secuencial As String = grdConfi.DataKeys(e.RowIndex).Value.ToString()
            Dim txtObservaciones As TextBox = CType(row.Cells(8).Controls(0), TextBox)
            Dim observaciones As String = txtObservaciones.Text.Trim()

            ' Actualizar en la base de datos
            Dim sqlUpdate As String = "UPDATE " & database & "..CONTABILIDAD " &
                                      "SET OBSERVACIONES = '" & observaciones.Replace("'", "''") & "' " &
                                      "WHERE SECUENCIAL_INCAPACIDAD = " & secuencial

            Dim resultado As Integer = cls.Ejecutar(sqlUpdate)

            If resultado > 0 Then
                reportarExito("Observaciones actualizadas correctamente.")
                Me.grdConfi.EditIndex = -1

                If txtBusNumRad.Text.Trim() <> "" OrElse
                   txtBusNumIdent.Text.Trim() <> "" OrElse
                   txtBusFecIni.Text.Trim() <> "" OrElse
                   txtBusFecFF.Text.Trim() <> "" Then
                    cargarBusqueda()
                Else
                    cargarListado()
                End If
            Else
                reportarError("No se pudo actualizar las observaciones.")
            End If

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

#End Region
#Region "Funciones usuario"
    Private Sub cargarListado()
        Try

            Dim sql As String
            sql = "SELECT * " &
              "FROM " & database & "..CONTABILIDAD " &
              "WHERE CONTABILIDAD.ORIGEN NOT IN ('EXCEL') and secuencial_incapacidad NOT IN (" &
              "SELECT TRY_CAST(Secuencial_kactus AS INT) FROM " & database & "..historial_husi " &
              "WHERE TRY_CAST(Secuencial_kactus AS INT) IS NOT NULL)  "

            Dim ds As DataSet
            ds = cls.CrearDS(sql)

            If ds.Tables(0).Rows.Count = 0 Then
                reportarAdvertencia("No existen radicaciones registradas.")
            End If
            grdConfi.DataSource = ds
            grdConfi.DataBind()

        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub



    Private Sub cargarBusqueda()
        Try
            Dim nit As String
            Dim palabraAnd As String = " AND "
            Dim queryInicio As String
            Dim queryInicioBase As String
            Dim queryFinalBase As String

            Dim sql As String = "SELECT NIT FROM " & database & "..HISTORIAL_HUSI"
            Dim ds As DataSet = cls.CrearDS(sql)
            If ds.Tables(0).Rows.Count > 0 Then
                nit = ds.Tables(0).Rows(0)("NIT").ToString()
            Else
                nit = String.Empty
            End If

            Dim queryBase As String = "SELECT * FROM " & database & "..CONTABILIDAD WHERE NIT = '" & nit & "' "
            Dim querySinHistorial As String = "SELECT * FROM " & database & "..CONTABILIDAD WHERE NIT = '" & nit & "' " &
                                          "AND SECUENCIAL_INCAPACIDAD NOT IN (SELECT SECUENCIAL_KACTUS FROM " & database & "..HISTORIAL_HUSI)"
            Dim queryFinal As String = " ORDER BY FECHA_INICIO_INCAPACIDAD DESC"
            If Me.txtBusNumRad.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " SECUENCIAL_INCAPACIDAD = '" & Me.txtBusNumRad.Text.Trim() & "' "
            End If
            If Me.txtBusNumIdent.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " NUMERO_IDENTIFICACION = '" & Me.txtBusNumIdent.Text.Trim() & "' "
            End If
            If Me.txtBusFecIni.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " FECHA_ACUMULA = '" & Me.txtBusFecIni.Text.Trim() & "' "
            End If
            If Me.txtBusFecFF.Text.Trim() <> "" Then
                queryInicio = queryInicio & palabraAnd & " CONCEPTO = '" & Me.txtBusFecFF.Text.Trim() & "' "
            End If

            If queryInicio <> queryInicioBase Then
                ds = cls.CrearDS(queryInicio & queryFinalBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            Else
                ds = cls.CrearDS(queryInicioBase)
                If ds.Tables(0).Rows.Count = 0 Then
                    reportarAdvertencia("No existe ningún tipo de radicación que cumpla las condiciones de busqueda.")
                End If
                Me.grdConfi.DataSource = ds
                Me.grdConfi.DataBind()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub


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