Attribute VB_Name = "LoaderEvents"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Class Module: LoaderEvents - события Word для повторной попытки запустить ядро после запуска Word
Option Explicit

Private WithEvents app As Word.Application

Private Sub Class_Initialize()
    Set app = Word.Application
End Sub

Private Sub app_WindowSelectionChange(ByVal Sel As Selection)
    Loader.RetryLoad
End Sub

Private Sub app_DocumentChange()
    Loader.RetryLoad
End Sub

Private Sub app_WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
    Loader.RetryLoad
End Sub
