' Class Module: ClauseModel

' Назначение: Объектная модель для хранения данных одного пункта договора (DTO)
Option Explicit

' Базовые идентификаторы
Public id As String
Public Name As String ' Системное имя пункта (атрибут name в XML)
Public NameEn As String

' Заголовки
Public TitleRu As String
Public TitleEn As String

' Содержимое
Public ContentRu As String
Public ContentEn As String

' Уровень форматирования (отступ)
Public level As String

' ID родительской папки (для выделения в TreeView)
Public folderId As String

' Дополнительные поля (Augment clause)
Public Keywords As String
Public Description As String
Public Comments As String

' Атрибуты: строки "имя<символ 31>значение", разделённые vbLf
Public AttrsText As String

' Путь к папке (для результатов поиска)
Public FolderPath As String

' Статус избранного
Public IsFavorite As Boolean



' --- Опционально: методы для удобной работы внутри объекта ---

' Метод проверки наличия английского перевода
Public Function HasEnglishTranslation() As Boolean
    HasEnglishTranslation = (Len(Trim(ContentEn)) > 0 Or Len(Trim(TitleEn)) > 0)
End Function

' Метод для быстрой очистки объекта
Public Sub Clear()
    id = ""
    Name = ""
    TitleRu = ""
    TitleEn = ""
    ContentRu = ""
    ContentEn = ""
    level = "1"
    folderId = ""
    IsFavorite = False
End Sub