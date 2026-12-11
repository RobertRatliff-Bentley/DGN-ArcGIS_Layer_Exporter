VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFeature"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
' One GIS feature: a geometry kind, its parts and its attribute row.
Option Explicit

Public Kind As String           ' POINT / TEXT / LINE / POLYGON
Public Parts As Collection      ' each part = Double(0 To n - 1, 0 To 2)  (x, y, z)
Public Attrs As Object          ' Scripting.Dictionary  field name -> value
Public R As Long
Public G As Long
Public B As Long

Private Sub Class_Initialize()
    Set Parts = New Collection
    R = 128: G = 128: B = 128
End Sub
