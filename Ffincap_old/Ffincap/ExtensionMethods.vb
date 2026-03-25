Imports System.Runtime.CompilerServices

Public Module ExtensionMethods

    <Extension>
    Public Function Also(Of T)(value As T, action As Action(Of T)) As T
        action(value)
        Return value
    End Function

End Module