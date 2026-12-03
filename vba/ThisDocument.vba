Option Explicit
' События Word для фоновой синхронизации: работает и со старой панелью (до 1.3), которая не передаёт
' сигнал раз в 5 секунд. Пока человек работает в Word (курсор, переключение документов), не чаще
' раза в 5 секунд выполняется фоновая проверка - синхронизация с базой раз в минуту.
Private WithEvents app As Word.Application

Public Sub HookApp()
    If app Is Nothing Then Set app = Word.Application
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
