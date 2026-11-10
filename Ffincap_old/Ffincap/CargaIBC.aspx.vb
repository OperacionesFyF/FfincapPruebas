Imports System.IO
Imports System.Text
Imports ExcelDataReader
Imports System.Data
Public Class CargaIBC
    Inherits System.Web.UI.Page
#Region "Propiedades Forma"
    Dim cls As New clsDatos
    Dim sql As String
    Dim ds As DataSet
#End Region
#Region "Acciones Forma"
    Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
        Try
            If Not IsPostBack Then
                inicializarAdvertencia()
                inicializarError()
                inicializarExito()
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Acciones objetos"
    Protected Sub btnCargar_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnCargar.Click
        Try
            cargarArchivoExcel()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
    Protected Sub btnDescargarNoCargados_Click(ByVal sender As Object, ByVal e As EventArgs) Handles btnDescargarNoCargados.Click
        Try
            descargarNoCargados()
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub
#End Region
#Region "Funciones usuario"
    Private Sub cargarArchivoExcel()
        Try
            Dim nombre As String = If(Session("usuario") IsNot Nothing, Session("usuario").ToString(), "SISTEMA")

            If Not Me.FileUploader.HasFile Then
                reportarError("El archivo especificado no existe. Favor validar.")
                Return
            End If

            Dim extension As String = Path.GetExtension(FileUploader.FileName).ToLower()
            If extension <> ".xlsx" AndAlso extension <> ".xls" Then
                reportarError("El archivo debe ser un Excel (.xlsx o .xls).")
                Return
            End If

            Dim uploadFolderPath As String = Server.MapPath("~/Upload/")
            If Not Directory.Exists(uploadFolderPath) Then Directory.CreateDirectory(uploadFolderPath)

            Dim fileName As String = Path.GetFileName(FileUploader.FileName)
            Dim filePath As String = Path.Combine(uploadFolderPath, fileName)
            FileUploader.SaveAs(filePath)

            Dim totalLeidas As Integer = 0
            Dim exitosas As Integer = 0
            Dim errores As Integer = 0
            Dim noCargados As Integer = 0
            Dim listaNoCargados As New List(Of NoCargadoItem)

            Dim agrupacionIBC As New Dictionary(Of String, Decimal)
            Dim dicInfo As New Dictionary(Of String, String)
            Using stream As FileStream = File.Open(filePath, FileMode.Open, FileAccess.Read)
                Using reader As IExcelDataReader = ExcelReaderFactory.CreateReader(stream)
                    Dim result As DataSet = reader.AsDataSet()

                    If result.Tables.Count = 0 Then
                        reportarError("El archivo no contiene hojas válidas.")
                        Return
                    End If

                    Dim table As DataTable = result.Tables(0)
                    If table.Columns.Count < 12 Then
                        reportarError("El archivo no tiene la estructura esperada (faltan columnas).")
                        Return
                    End If

                    For i As Integer = 4 To table.Rows.Count - 1
                        Dim row As DataRow = table.Rows(i)
                        totalLeidas += 1

                        Dim numIdent As String = row(6).ToString().Trim()
                        Dim nombreEmp As String = row(8).ToString().Trim()
                        Dim ibcStr As String = row(11).ToString().Trim()

                        If String.IsNullOrEmpty(numIdent) Then Continue For
                        ibcStr = ibcStr.Replace("$", "").Replace(" ", "")
                        If ibcStr.Contains(",") Then
                            ibcStr = ibcStr.Replace(".", "").Replace(",", ".")
                        Else
                            ibcStr = ibcStr.Replace(".", "")
                        End If

                        Dim ibcVal As Decimal = 0
                        Decimal.TryParse(ibcStr, Globalization.NumberStyles.Any, Globalization.CultureInfo.InvariantCulture, ibcVal)

                        If agrupacionIBC.ContainsKey(numIdent) Then
                            agrupacionIBC(numIdent) += ibcVal
                        Else
                            agrupacionIBC(numIdent) = ibcVal
                            dicInfo(numIdent) = nombreEmp
                        End If
                    Next
                End Using
            End Using

            If File.Exists(filePath) Then File.Delete(filePath)

            If agrupacionIBC.Count = 0 Then
                reportarAdvertencia("El archivo no contiene datos válidos.")
                Return
            End If


            Dim nit As String = "860074450"
            Dim listaCedulas As List(Of String) = agrupacionIBC.Keys.ToList()
            Dim cedulasExistentes As New HashSet(Of String)

            Dim sqlEmpleados As String = $"SELECT NUMERO_IDENTIFICACION FROM EMPLEADO WHERE NIT_EMPRESA = '{nit}'"
            Dim dsEmpleados As DataSet = cls.CrearDS(sqlEmpleados)

            If dsEmpleados IsNot Nothing AndAlso dsEmpleados.Tables.Count > 0 Then
                For Each r As DataRow In dsEmpleados.Tables(0).Rows
                    cedulasExistentes.Add(r("NUMERO_IDENTIFICACION").ToString().Trim())
                Next
            End If

            Dim cedulasAActualizar As New List(Of String)

            For Each numIdent In listaCedulas
                If cedulasExistentes.Contains(numIdent) Then
                    cedulasAActualizar.Add(numIdent)
                    exitosas += 1
                Else
                    noCargados += 1
                    listaNoCargados.Add(New NoCargadoItem With {
                        .NIT = nit,
                        .NUMERO_IDENTIFICACION = numIdent,
                        .Motivo = $"No existe en EMPLEADO. IBC calculado: {agrupacionIBC(numIdent)}"
                    })
                End If
            Next


            Dim tamanoBloque As Integer = 1000

            For i As Integer = 0 To cedulasAActualizar.Count - 1 Step tamanoBloque
                Dim bloqueCedulas As List(Of String) = cedulasAActualizar.Skip(i).Take(tamanoBloque).ToList()
                Dim sbSql As New StringBuilder()

                For Each numIdent In bloqueCedulas
                    Dim ibcTotal As Decimal = agrupacionIBC(numIdent)
                    Dim ibcFormat As String = ibcTotal.ToString(Globalization.CultureInfo.InvariantCulture)

                    sbSql.AppendLine($"UPDATE EMPLEADO SET IBC = {ibcFormat} WHERE NIT_EMPRESA='{nit}' AND NUMERO_IDENTIFICACION='{numIdent}';")
                Next

                If sbSql.Length > 0 Then
                    cls.Ejecutar(sbSql.ToString())
                End If
            Next

            ocultarProcesamientoOk()
            ActualizarInterfaz(totalLeidas, exitosas, errores, noCargados, listaNoCargados)
            reportarExito($"Archivo procesado. Filas leídas: {totalLeidas} | Empleados actualizados: {exitosas} | No encontrados: {noCargados}")

        Catch ex As Exception
            reportarError("Error procesando el archivo: " & ex.Message)
        End Try
    End Sub

    Private Sub ActualizarInterfaz(totalLeidas As Integer, exitosas As Integer, errores As Integer,
                                    noCargados As Integer, listaNoCargados As List(Of NoCargadoItem))
        Try
            txtTotalLeidas.Text = totalLeidas.ToString()
            txtNumCargaExitosa.Text = exitosas.ToString()
            txtNumCargaError.Text = errores.ToString()
            txtNumNoCargados.Text = noCargados.ToString()

            lblTotalLeidas.Visible = True
            lblNumCargaExitosa.Visible = True
            lblNumCargaError.Visible = True
            lblNumNoCargados.Visible = True

            txtTotalLeidas.Visible = True
            txtNumCargaExitosa.Visible = True
            txtNumCargaError.Visible = True
            txtNumNoCargados.Visible = True

            If listaNoCargados IsNot Nothing AndAlso listaNoCargados.Count > 0 Then
                gvNoCargados.DataSource = listaNoCargados
                gvNoCargados.DataBind()
                gvNoCargados.Visible = True
                lblDetalleNoCargados.Visible = True
                btnDescargarNoCargados.Visible = True
                ViewState("NoCargados") = listaNoCargados
            Else
                gvNoCargados.Visible = False
                lblDetalleNoCargados.Visible = False
                btnDescargarNoCargados.Visible = False
                ViewState("NoCargados") = Nothing
            End If
        Catch ex As Exception
            reportarError(ex.Message)
        End Try
    End Sub

    Private Sub descargarNoCargados()
        Try
            Dim lista As List(Of NoCargadoItem) = TryCast(ViewState("NoCargados"), List(Of NoCargadoItem))
            If lista Is Nothing OrElse lista.Count = 0 Then
                reportarAdvertencia("No hay registros no cargados para descargar.")
                Return
            End If

            Dim sb As New StringBuilder()
            sb.AppendLine("NIT;NUMERO_IDENTIFICACION;MOTIVO")

            For Each item As NoCargadoItem In lista
                sb.AppendLine($"{item.NIT};{item.NUMERO_IDENTIFICACION};{item.Motivo}")
            Next

            Dim bytes As Byte() = Encoding.UTF8.GetBytes(sb.ToString())
            Response.Clear()
            Response.ContentType = "text/csv"
            Response.AddHeader("Content-Disposition", "attachment; filename=NoCargados_" & DateTime.Now.ToString("yyyyMMddHHmmss") & ".csv")
            Response.BinaryWrite(bytes)
            Response.End()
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

#Region "Clase auxiliar"
    <Serializable>
    Public Class NoCargadoItem
        Public Property NIT As String
        Public Property NUMERO_IDENTIFICACION As String
        Public Property Motivo As String
    End Class
#End Region

End Class