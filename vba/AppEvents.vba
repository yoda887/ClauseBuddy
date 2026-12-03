Attribute VB_Name = "AppEvents"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' Class Module: AppEvents
' События Word для фоновой синхронизации: работает и со старой панелью (до 1.3), которая не передаёт
' сигнал раз в 5 секунд. Пока человек работает в Word (курсор, переключение документов), не чаще
' раза в 5 секунд выполняется фоновая проверка - синхронизация с базой раз в минуту.
Option Explicit

Private WithEvents app As Word.Application

Private Sub Class_Initialize()
    Set app = Word.Application
End Sub

Private Sub app_WindowSelectionChange(ByVal Sel As Selection)
    Utils.EventTick
End Sub

Private Sub app_DocumentChange()
    Utils.EventTick
End Sub

Private Sub app_WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
    Utils.EventTick
End Sub
