Attribute VB_Name = "modulkoneksi"
Public s As String
Public Sub connect(server, port, db, uid, pwd As String)
    s = "DRIVER={MySQL ODBC 3.51 Driver};SERVER=" _
        & server & ";PORT=" & port & ";DATABASE=" _
        & db & ";UID=" & uid & ";PWD=" & pwd
End Sub


