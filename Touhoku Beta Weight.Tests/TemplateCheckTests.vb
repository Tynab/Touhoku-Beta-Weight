Imports Microsoft.VisualStudio.TestTools.UnitTesting

<TestClass>
Public Class TemplateCheckTests
    Private Shared Function Sheet(shift As Integer, Optional uBolt As String = "Ｕボルト (ｾｯﾄ)") As Dictionary(Of Integer, String)
        Dim rows As New Dictionary(Of Integer, String)
        For r = FIRST_ROW To LAST_ROW
            rows(r) = ""
        Next
        rows(237 + shift) = "フラットアンカーボルト (本) M12×350"
        rows(242 + shift) = "グリッパーM12アンカー用 (箱)"
        rows(243 + shift) = "グリッパーM12アンカー用 (箱)"
        rows(247 + shift) = "排水用スリーブホルダー・D10用 (個) 50ﾊﾟｲ 75ﾊﾟｲﾖｳ"
        rows(248 + shift) = "給水用スリーブホルダー・D10用 (個)"
        rows(249 + shift) = "養生シート輪木 (ｾｯﾄ) 3.6×5.4"
        rows(266 + shift) = "止水板 (巻)"
        rows(269 + shift) = "結束線メッキ450 (ｹｰｽ) 20kg"
        rows(270 + shift) = uBolt
        Return rows
    End Function

    <TestMethod>
    Public Sub BetaSheet_IsBeta()
        Assert.AreEqual(TemplateKind.Beta, Classify(Sheet(0)))
    End Sub

    <TestMethod>
    Public Sub ShiftedRows_AreUnknown()
        Assert.AreEqual(TemplateKind.Unknown, Classify(Sheet(1)))
        Assert.AreEqual(TemplateKind.Unknown, Classify(Sheet(-1)))
    End Sub

    <TestMethod>
    Public Sub HalfWidthAndSpaces_AreAccepted()
        Assert.AreEqual(TemplateKind.Beta, Classify(Sheet(0, "U ボルト")))
        Assert.AreEqual("Uボルト(セット)", NormalizeLabel("Ｕボルト (ｾｯﾄ)"))
    End Sub

    <TestMethod>
    Public Sub OtherSheets_AreUnknown()
        Assert.AreEqual(TemplateKind.Unknown, Classify(New Dictionary(Of Integer, String)))
        Assert.AreEqual(TemplateKind.Unknown, Classify(Nothing))
    End Sub

    <TestMethod>
    Public Sub OneMovedRow_IsUnknown()
        Dim rows = Sheet(0)
        rows(268) = rows(269)
        rows(269) = ""
        Assert.AreEqual(TemplateKind.Unknown, Classify(rows))
    End Sub

    <TestMethod>
    Public Sub TooFewNames_AreUnknown()
        Dim rows As New Dictionary(Of Integer, String) From {{269, "結束線"}}
        Assert.AreEqual(TemplateKind.Unknown, Classify(rows))
    End Sub

    <TestMethod>
    Public Sub NameOnTwoRows_IsIgnored()
        Dim rows = Sheet(0)
        rows(231) = "結束線 (メモ)"
        Assert.AreEqual(TemplateKind.Beta, Classify(rows))
    End Sub
End Class
