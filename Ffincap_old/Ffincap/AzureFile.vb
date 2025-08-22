Imports Azure.Storage.Files.Shares
Imports Azure.Storage.Files.Shares.Models
Imports iText.Kernel.Pdf
Imports iText.Kernel.Pdf.Canvas
Imports iText.Kernel.Pdf.Xobject
Imports iText.Kernel.Utils
Imports Microsoft.SqlServer
Imports System.Configuration
Imports System.EnterpriseServices.Internal
Imports System.IO
Imports System.Security.Cryptography.X509Certificates
Public Class AzureFile
    Private serviceClient As ShareServiceClient
    Private shareClient As ShareClient
    Private connectionString As String
    Private archivoCompartido As String = "soportes"
    Private carpetaTemporal As String = "carpetaTemporalForm"
    Private carpetaArchCarga As String
    Public Sub New()
        connectionString = ConfigurationManager.ConnectionStrings("azureFile").ConnectionString
        serviceClient = New ShareServiceClient(connectionString)
        shareClient = serviceClient.GetShareClient(archivoCompartido)
    End Sub
    Public Sub MostrarTodosArchivos()
        Try
            EnumerarArchivosEnDirectorio(shareClient.GetRootDirectoryClient(), "")
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try
    End Sub
    Private Sub EnumerarArchivosEnDirectorio(ByVal directoryClient As ShareDirectoryClient, ByVal relativePath As String)
        Try
            Dim files As IEnumerable(Of ShareFileItem) = directoryClient.GetFilesAndDirectories()
            For Each fileItem As ShareFileItem In files
                If Not fileItem.IsDirectory Then
                    Dim fileName As String = fileItem.Name
                    Debug.WriteLine("Ruta relativa del archivo: " & relativePath & fileName)
                Else
                    Dim subDirectoryClient As ShareDirectoryClient = directoryClient.GetSubdirectoryClient(fileItem.Name)
                    EnumerarArchivosEnDirectorio(subDirectoryClient, relativePath & fileItem.Name & "/")
                End If
            Next
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error." & ex.Message)
        End Try
    End Sub
    Public Function ExisteDirectorio(ByVal directorio As String) As Boolean
        Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)
        Return directoryClient.Exists()
    End Function
    Public Function ExisteArchivoPDF(ByVal directorio As String, ByVal archivo As String) As Boolean
        Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)
        Dim fileClient As ShareFileClient = directoryClient.GetFileClient(archivo)
        If fileClient.Exists() Then
            If archivo.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) Then
                Return True
            Else
                Return False
            End If
        Else
            Return False
        End If
    End Function
    Public Function ExisteArchivoExcel(ByVal directorio As String, ByVal archivo As String) As Boolean
        Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)
        Dim fileClient As ShareFileClient = directoryClient.GetFileClient(archivo)
        If fileClient.Exists() Then
            If archivo.EndsWith(".xls", StringComparison.OrdinalIgnoreCase) Or archivo.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) Then
                Return True
            Else
                Return False
            End If
        Else
            Return False
        End If
    End Function
    Public Function RetornarArchivoExcel(ByVal directorio As String, ByVal archivo As String) As ShareFileClient
        Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)
        Dim fileClient As ShareFileClient = directoryClient.GetFileClient(archivo)
        If fileClient.Exists() Then
            Return fileClient
        Else
            Return Nothing
        End If
    End Function
    Public Function CrearDirectorio(ByVal directorio As String)
        Try
            If Not ExisteDirectorio(directorio) Then
                Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)
                directoryClient.Create()
                Debug.WriteLine("Se crea el directorio")
                Return True
            Else
                Debug.WriteLine("Ya existe el directorio")
                Return True
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al crear el directorio: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function SubirArchivo(ByVal directorio As String, ByVal nuevoNombre As String, ByVal archivoStream As Stream)
        Try
            Dim fileClient As ShareFileClient = shareClient.GetDirectoryClient(directorio).GetFileClient(nuevoNombre)
            fileClient.Create(archivoStream.Length)
            fileClient.Upload(archivoStream)
            Debug.WriteLine("Se subió correctamente el archivo con el nuevo nombre: " & nuevoNombre)
            Return True
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al subir el archivo: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function SubirArchivoAzure(ByVal nit As String, ByVal numIdentificacion As String, ByVal archivoNombre As String, ByVal archivoStream As Stream)
        Try
            Dim dictorioCompleto As String = carpetaTemporal & "/" & nit & "/" & numIdentificacion
            Dim resultadoFinal As Boolean = True
            Dim resulDicTemporal As Boolean = CrearDirectorio(carpetaTemporal)
            If resulDicTemporal Then
                Debug.WriteLine("Ingreso al directorio temporal")
                Dim resulDicNit As Boolean = CrearDirectorio(carpetaTemporal & "/" & nit)
                If resulDicNit Then
                    Debug.WriteLine("Ingreso al directorio nit")
                    Dim resulDicCedu As Boolean = CrearDirectorio(dictorioCompleto)
                    If resulDicCedu Then
                        Debug.WriteLine("Ingreso al directorio cédula")
                        Dim resulArchivo As Boolean = SubirArchivo(dictorioCompleto, archivoNombre, archivoStream)
                        If resulArchivo Then
                            Debug.WriteLine("Se subio correctamente el archivo: " & archivoNombre)
                            Return resultadoFinal
                        Else
                            Debug.WriteLine("Ocurrio un error y no subio el archivo: " & archivoNombre)
                            Return resultadoFinal = False
                        End If
                    Else
                        Debug.WriteLine("Ocurrio un error y en la carpeta cédula, archivo: " & archivoNombre)
                        Return resultadoFinal = False
                    End If
                Else
                    Debug.WriteLine("Ocurrio un error y en la carpeta del nit, archivo: " & archivoNombre)
                    Return resultadoFinal = False
                End If
            Else
                Debug.WriteLine("Ocurrio un error y en la carpeta temporal, archivo: " & archivoNombre)
                Return resultadoFinal = False
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al subir el archivo: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function SubirArchivoAzureForm(ByVal nit As String, ByVal numIdentificacion As String, ByVal archivoNombre As String, ByVal archivoStream As Stream, ByVal numRadWeb As String)
        Try
            Dim dictorioCompleto As String = carpetaTemporal & "/" & nit & "/" & numIdentificacion
            Dim resultadoFinal As Boolean = True
            Dim resulDicTemporal As Boolean = CrearDirectorio(carpetaTemporal)
            If resulDicTemporal Then
                Debug.WriteLine("Ingreso al directorio temporal")
                Dim resulDicNit As Boolean = CrearDirectorio(carpetaTemporal & "/" & nit)
                If resulDicNit Then
                    Debug.WriteLine("Ingreso al directorio nit")
                    Dim resulDicCedu As Boolean = CrearDirectorio(dictorioCompleto)
                    If resulDicCedu Then
                        Debug.WriteLine("Ingreso al directorio cédula")
                        Dim resulDicNumRad As Boolean = CrearDirectorio(dictorioCompleto & "/" & numRadWeb)
                        If resulDicNumRad Then
                            Dim resulArchivo As Boolean = SubirArchivo(dictorioCompleto & "/" & numRadWeb, archivoNombre, archivoStream)
                            If resulArchivo Then
                                Debug.WriteLine("Se subio correctamente el archivo: " & archivoNombre)
                                Return resultadoFinal
                            Else
                                Debug.WriteLine("Ocurrio un error y no subio el archivo: " & archivoNombre)
                                Return resultadoFinal = False
                            End If
                        Else
                            Debug.WriteLine("Ocurrio un error y en la carpeta número de radicación, archivo: " & archivoNombre)
                            Return resultadoFinal = False
                        End If
                    Else
                        Debug.WriteLine("Ocurrio un error y en la carpeta cédula, archivo: " & archivoNombre)
                        Return resultadoFinal = False
                    End If
                Else
                    Debug.WriteLine("Ocurrio un error y en la carpeta del nit, archivo: " & archivoNombre)
                    Return resultadoFinal = False
                End If
            Else
                Debug.WriteLine("Ocurrio un error y en la carpeta temporal, archivo: " & archivoNombre)
                Return resultadoFinal = False
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al subir el archivo: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function SubirArchivoCargaAzure(ByVal carpetaCarga As String, ByVal archivoNombre As String, ByVal archivoStream As Stream)
        Try
            Dim dictorioCompleto As String = carpetaArchCarga & "/" & carpetaCarga
            Dim resultadoFinal As Boolean = True
            Dim resulDicTemporal As Boolean = CrearDirectorio(carpetaArchCarga)
            If resulDicTemporal Then
                Debug.WriteLine("Ingreso al directorio temporal")
                Dim resulDicCarga As Boolean = CrearDirectorio(dictorioCompleto)
                If resulDicCarga Then
                    Debug.WriteLine("Ingreso al directorio de carga")
                    Dim resulArchivo As Boolean = SubirArchivo(dictorioCompleto, archivoNombre, archivoStream)
                    If resulArchivo Then
                        Debug.WriteLine("Se subio correctamente el archivo: " & archivoNombre)
                        Return resultadoFinal
                    Else
                        Debug.WriteLine("Ocurrio un error y no subio el archivo: " & archivoNombre)
                        Return resultadoFinal = False
                    End If
                Else
                    Debug.WriteLine("Ocurrio un error y en la carpeta de carga, archivo: " & archivoNombre)
                    Return resultadoFinal = False
                End If
            Else
                Debug.WriteLine("Ocurrio un error y en la carpeta temporal, archivo: " & archivoNombre)
                Return resultadoFinal = False
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al subir el archivo: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function DescargarArchivoAzure(ByVal directorio As String, ByVal nombreArchivo As String, ByVal rutaDescarga As String) As Boolean
        Try
            Dim fileClient As ShareFileClient = shareClient.GetDirectoryClient(directorio).GetFileClient(nombreArchivo)
            If fileClient.Exists() Then
                Dim fileStream As Stream = fileClient.OpenRead()
                Dim rutaCompleta As String = Path.Combine(rutaDescarga, nombreArchivo)
                Using fileStreamLocal As FileStream = File.Create(rutaCompleta)
                    fileStream.CopyTo(fileStreamLocal)
                End Using
                Return True
            Else
                Debug.WriteLine("El archivo no existe en Azure Storage.")
                Return False
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al descargar el archivo: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function DescargarTodosArchivoAzure(ByVal directorio As String, ByVal rutaDescarga As String) As Boolean
        Try
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)
            If directoryClient.Exists() Then
                For Each fileItem In directoryClient.GetFilesAndDirectories()
                    If TypeOf fileItem Is ShareFileItem Then
                        Dim fileName As String = fileItem.Name
                        Dim fileClient As ShareFileClient = directoryClient.GetFileClient(fileName)
                        Dim fileStream As Stream = fileClient.OpenRead()
                        Dim rutaCompleta As String = Path.Combine(rutaDescarga, fileName)
                        Using fileStreamLocal As FileStream = File.Create(rutaCompleta)
                            fileStream.CopyTo(fileStreamLocal)
                        End Using
                    End If
                Next
                Return True
            Else
                Debug.WriteLine("El directorio no existe en Azure Storage.")
                Return False
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al descargar los archivos: " & ex.Message)
            Return False
        End Try
    End Function
    Private Sub UnirArchivosPDF(ByVal rutasArchivos As List(Of String), ByVal rutaArchivoCombinado As String)
        Try
            Using pdfWriter As New PdfWriter(rutaArchivoCombinado)
                Using pdfDocument As New PdfDocument(pdfWriter)
                    For Each rutaArchivo In rutasArchivos
                        Using pdfReader As New PdfReader(rutaArchivo)
                            Dim pdfDocumentSource As New PdfDocument(pdfReader)
                            Dim numPaginas As Integer = pdfDocumentSource.GetNumberOfPages()
                            For i As Integer = 1 To numPaginas
                                Dim pagina As PdfPage = pdfDocument.AddNewPage()
                                Dim pdfCanvas As PdfCanvas = New PdfCanvas(pagina)
                                Dim pdfFormXObject As PdfFormXObject = pdfDocumentSource.GetPage(i).CopyAsFormXObject(pdfDocument)
                                pdfCanvas.AddXObjectAt(pdfFormXObject, 0, 0)
                            Next
                        End Using
                    Next
                End Using
            End Using
        Catch ex As Exception
            Throw New System.Exception("Error al unir archivos PDF: " & ex.Message)
        End Try
    End Sub
    Public Function DescargarYUnirArchivosAzure(ByVal directorio As String, ByVal rutaDescarga As String, ByVal rutaArchivoCombinado As String) As Boolean
        Try
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)
            If directoryClient.Exists() Then
                Dim rutasArchivos As New List(Of String)
                For Each fileItem In directoryClient.GetFilesAndDirectories()
                    If TypeOf fileItem Is ShareFileItem Then
                        Dim fileName As String = fileItem.Name
                        Dim fileClient As ShareFileClient = directoryClient.GetFileClient(fileName)
                        Dim fileStream As Stream = fileClient.OpenRead()
                        Dim rutaLocal As String = Path.Combine(rutaDescarga, fileName)
                        Using fileStreamLocal As FileStream = File.Create(rutaLocal)
                            fileStream.CopyTo(fileStreamLocal)
                        End Using
                        rutasArchivos.Add(rutaLocal)
                    End If
                Next
                UnirArchivosPDF(rutasArchivos, rutaArchivoCombinado)
                Return True
            Else
                Debug.WriteLine("El directorio no existe en Azure Storage.")
                Return False
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al descargar y unir los archivos: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function EliminarCarpetaAzure(ByVal directorio As String) As Boolean
        Try
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(directorio)

            If directoryClient.Exists() Then
                directoryClient.Delete()
                Return True
            Else
                Debug.WriteLine("La carpeta no existe en Azure Storage.")
                Return False
            End If
        Catch ex As Exception
            Debug.WriteLine("Ha ocurrido un error al eliminar la carpeta: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function EliminarArchivoAzure(ByVal directorio As String, ByVal nombreArchivo As String) As Boolean
        Try
            Dim fileClient As ShareFileClient = shareClient.GetDirectoryClient(directorio).GetFileClient(nombreArchivo)

            If fileClient.Exists() Then
                fileClient.Delete()
                Return True
            Else
                Debug.WriteLine("El archivo no existe en Azure Storage.")
                Return False
            End If
        Catch ex As Exception
            Debug.WriteLine("Ha ocurrido un error al eliminar el archivo: " & ex.Message)
            Return False
        End Try
    End Function
    Public Function ObtenerNombresArchivosEnCarpetaAzure(ByVal directorio As String) As List(Of String)
        Dim nombresArchivos As New List(Of String)
        Try
            Dim directoryClient As ShareDirectoryClient = shareClient.GetDirectoryClient(Path.Combine(archivoCompartido, directorio))
            If directoryClient.Exists() Then
                For Each item In directoryClient.GetFilesAndDirectories()
                    nombresArchivos.Add(item.Name)
                    Debug.WriteLine("Nombre archivo: " & item.Name)
                Next
            Else
                Debug.WriteLine("La carpeta no existe en Azure Storage.")
            End If
        Catch ex As Exception
            Throw New System.Exception("Ha ocurrido un error al obtener los nombres de los archivos: " & ex.Message)
        End Try
        Return nombresArchivos
    End Function
End Class
