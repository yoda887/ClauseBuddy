Option Explicit
' Повторное подключение ядра, если при запуске Word оно не подключилось (Application.OnTime здесь не срабатывает)
Private WithEvents app As Word.Application

Public Sub HookApp()
    Set app = Word.Application
End Sub

Public Sub UnhookApp()
    Set app = Nothing
End Sub

Private Sub app_DocumentChange()
    Loader.RetryLoad
End Sub

Private Sub app_WindowActivate(ByVal Doc As Document, ByVal Wn As Window)
    Loader.RetryLoad
End Sub
