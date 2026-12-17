Imports System.Text

''' <summary>
''' Kind of order sheet, told apart by where the parts list stands.
''' </summary>
Public Enum TemplateKind
    ''' <summary>The ベタ sheet this app writes to: every part name found stands on the row the app writes to.</summary>
    Beta
    ''' <summary>Not recognised: another order sheet, or a ベタ sheet with rows added or removed.</summary>
    Unknown
End Enum

''' <summary>
''' Checks that a worksheet is the ベタ template before anything is written, by looking for
''' the names of the parts list on the rows Util.Parts writes to.
''' </summary>
Public Module TemplateCheck
    ''' <summary>First row read from the sheet.</summary>
    Public Const FIRST_ROW As Integer = 230

    ''' <summary>Last row read from the sheet.</summary>
    Public Const LAST_ROW As Integer = 275

    ''' <summary>
    ''' Part names (after NFKC, without spaces) and the row they stand on in the ベタ sheet.
    ''' These are the rows Util.Parts writes to. Names found on several rows of the list
    ''' (グリッパー, 樹脂スペーサー, アンカーボルトセット...) are left out.
    ''' </summary>
    Private ReadOnly Markers As New Dictionary(Of String, Integer) From {
        {"フラットアンカーボルト", 237},
        {"排水用スリーブホルダー", 247},
        {"給水用スリーブホルダー", 248},
        {"養生シート", 249},
        {"偏心用鉄筋ベース", 265},
        {"止水板", 266},
        {"天端ビス", 268},
        {"結束線", 269},
        {"Uボルト", 270}
    }

    ''' <summary>Fewest markers that must each be found on exactly one row to decide.</summary>
    Private Const MIN_FOUND As Integer = 2

    ''' <summary>
    ''' NFKC (full-width letters become ASCII, half-width katakana become full-width) without white space.
    ''' </summary>
    ''' <param name="text">Cell text.</param>
    ''' <returns>Normalized text, never Nothing.</returns>
    Public Function NormalizeLabel(text As String) As String
        If text Is Nothing Then
            Return ""
        End If
        Dim sb As New StringBuilder(text.Length)
        For Each c In text.Normalize(NormalizationForm.FormKC)
            If Not Char.IsWhiteSpace(c) Then
                sb.Append(c)
            End If
        Next
        Return sb.ToString()
    End Function

    ''' <summary>
    ''' Decide the kind of sheet from the text of rows FIRST_ROW to LAST_ROW.
    ''' Beta when at least MIN_FOUND markers are found and every one found stands on its own row.
    ''' A marker found on more than one row is ignored. Anything else is Unknown.
    ''' </summary>
    ''' <param name="rowTexts">Row number to all the text on that row.</param>
    ''' <returns>Kind of sheet.</returns>
    Public Function Classify(rowTexts As IDictionary(Of Integer, String)) As TemplateKind
        If rowTexts Is Nothing Then
            Return TemplateKind.Unknown
        End If
        Dim found = 0
        For Each marker In Markers
            Dim rows As New List(Of Integer)
            For Each row In rowTexts
                If NormalizeLabel(row.Value).Contains(marker.Key) Then
                    rows.Add(row.Key)
                End If
            Next
            If rows.Count = 1 Then
                If rows(0) <> marker.Value Then
                    Return TemplateKind.Unknown
                End If
                found += 1
            End If
        Next
        Return If(found >= MIN_FOUND, TemplateKind.Beta, TemplateKind.Unknown)
    End Function
End Module
