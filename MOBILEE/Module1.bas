Attribute VB_Name = "Module1"
Public C As ADODB.Connection
Public R As ADODB.Recordset
Public SQL As String
Public Function CONN()
Set C = New ADODB.Connection
C.Open "PROVIDER=MSDAORA.1;USER ID=PRJ2531D/PRJ2531D;PERSIST SECURITY INFO=TRUE"
Set R = New ADODB.Recordset
End Function
