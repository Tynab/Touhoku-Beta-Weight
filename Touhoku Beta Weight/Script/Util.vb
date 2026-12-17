Friend Module Util
    ''' <summary>
    ''' 運賃 (2トン車).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Fare(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetNumber("BA271", 1)
            plan.SetNumber("BA158", 3) ' D16
            plan.SetNumber("BA159", 2) ' D13
            plan.SetNumber("BA160", 4) ' D10
        Else
            plan.SetNumber("BA161", 2) ' D16
            plan.SetNumber("BA162", 1) ' D13
            plan.SetNumber("BA163", 3) ' D10
        End If
    End Sub

    ''' <summary>
    ''' 外周深GL-300.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit300(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA17", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA18", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA19", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA20", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA21", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA22", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA23", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA24", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' 外周/内周GL-150.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub Unit150(plan As WritePlan)
        plan.SetCount("BA27", DtlNInp(vbTab & "  4G: "))
        plan.SetCount("BA28", DtlNInp(vbTab & "3.5G: "))
        plan.SetCount("BA29", DtlNInp(vbTab & "  3G: "))
        plan.SetCount("BA30", DtlNInp(vbTab & "2.5G: "))
        plan.SetCount("BA31", DtlNInp(vbTab & "  2G: "))
        plan.SetCount("BA32", DtlNInp(vbTab & "1.5G: "))
        plan.SetCount("BA33", DtlNInp(vbTab & "  1G: "))
        plan.SetCount("BA34", DtlNInp(vbTab & "0.5G: "))
    End Sub

    ''' <summary>
    ''' 外周深GL-300/+30.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit300Cut(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA36", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA37", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA38", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA39", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA40", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA41", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA42", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA43", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' 外周深GL-400.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit400(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA81", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA82", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA83", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA84", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA85", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA86", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA87", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA88", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' 外周深GL-500.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit500(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA45", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA46", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA47", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA48", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA49", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA50", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA51", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA52", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' 外周深GL-500/+30.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit500Cut(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA54", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA55", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA56", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA57", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA58", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA59", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA60", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA61", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' 外周深GL-600.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit600(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA63", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA64", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA65", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA66", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA67", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA68", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA69", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA70", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' 外周深GL-700.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit700(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA72", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA73", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA74", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA75", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA76", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA77", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA78", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA79", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' ガレージ外周GL-300.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Unit300Gar(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA90", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA91", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA92", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA93", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA94", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA95", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA96", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA97", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' スラブユニット.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub SlabUnit(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA99", DtlNInp(vbTab & "  4G: "))
            plan.SetCount("BA100", DtlNInp(vbTab & "3.5G: "))
            plan.SetCount("BA101", DtlNInp(vbTab & "  3G: "))
            plan.SetCount("BA102", DtlNInp(vbTab & "2.5G: "))
            plan.SetCount("BA103", DtlNInp(vbTab & "  2G: "))
            plan.SetCount("BA104", DtlNInp(vbTab & "1.5G: "))
            plan.SetCount("BA105", DtlNInp(vbTab & "  1G: "))
            plan.SetCount("BA106", DtlNInp(vbTab & "0.5G: "))
        End If
    End Sub

    ''' <summary>
    ''' 電気温水器.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="value">Value.</param>
    Friend Sub ElecWtrHtr(plan As WritePlan, value As Integer)
        If value > 0 Then
            plan.SetNumber("BA107", value)
        Else
            plan.Clear("BA107")
        End If
    End Sub

    ''' <summary>
    ''' スリーブ.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="branch">Branch GL-300.</param>
    ''' <param name="unitSlab">Slab unit.</param>
    Friend Sub Sleeve(plan As WritePlan, branch As Boolean, unitSlab As Boolean)
        If branch Then
            Dim value = HdrNInp(vbTab & vbTab & "スリーブ: ")
            If value > 0 Then
                SleeveMain(plan, unitSlab, value)
                plan.SetNumber("BA222", value)
            End If
        Else
            Dim value = HdrNInpDesc(vbTab & vbTab & "スリーブ ", "(フック ※)")
            If value > 0 Then
                SleeveMain(plan, unitSlab, value)
            End If
        End If
    End Sub

    ''' <summary>
    ''' Sleeve main.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="unitSlab">Slab unit.</param>
    ''' <param name="value">Value.</param>
    Private Sub SleeveMain(plan As WritePlan, unitSlab As Boolean, value As Integer)
        If unitSlab Then
            plan.SetNumber("BA219", value)
        Else
            plan.SetNumber("BA219", value + 2)
        End If
        plan.SetNumber("BA220", value)
        plan.SetNumber("BA221", value)
        plan.SetNumber("BA224", value)
    End Sub

    ''' <summary>
    ''' ストレート.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub JtStr(plan As WritePlan)
        plan.SetCount("BA166", DtlNInp(vbTab & "D16: "))
        plan.SetCount("BA165", DtlNInp(vbTab & "D13: "))
        plan.SetCount("BA164", DtlNInp(vbTab & "D10: "))
    End Sub

    ''' <summary>
    ''' コーナー.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub JtCor(plan As WritePlan)
        plan.SetCount("BA169", DtlNInp(vbTab & "D16: "))
        plan.SetCount("BA168", DtlNInp(vbTab & "D13: "))
        plan.SetCount("BA167", DtlNInp(vbTab & "D10: "))
    End Sub

    ''' <summary>
    ''' ロングコーナー.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub LongCor(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA173", DtlNInp(vbTab & "D16 ( 750×2250): "))
            plan.SetCount("BA171", DtlNInp(vbTab & "D16 ( 750×1750): "))
            plan.SetCount("BA172", DtlNInp(vbTab & "D16 ( 750×1250): "))
            plan.SetCount("BA174", DtlNInp(vbTab & "D16 (1250×1750): "))
            plan.SetCount("BA176", DtlNInp(vbTab & "D10 ( 500×1500): "))
            plan.SetCount("BA175", DtlNInp(vbTab & "D10 ( 500×1000): "))
        End If
    End Sub

    ''' <summary>
    ''' 端部 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Edge(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA178", DtlNInp(vbTab & "670×780: "))
            plan.SetCount("BA177", DtlNInp(vbTab & "570×780: "))
            plan.SetCount("BA170", DtlNInp(vbTab & "390×700: "))
        End If
    End Sub

    ''' <summary>
    ''' クランク.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Crank(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA184", DtlNInp(vbTab & "D16 (750×920×750): "))
            plan.SetCount("BA185", DtlNInp(vbTab & "D10 (500×910×500): "))
            plan.SetCount("BA186", DtlNInp(vbTab & "D16 (750×465×750): "))
            plan.SetCount("BA187", DtlNInp(vbTab & "D10 (500×460×500): "))
        End If
    End Sub

    ''' <summary>
    ''' 島 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Island(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA180", DtlNInp(vbTab & "390×910×390: "))
            plan.SetRebar("212", "390×690×390", 2.4, DtlNInp(vbTab & "390×690×390: "))
            plan.SetCount("BA179", DtlNInp(vbTab & "390×455×390: "))
        End If
    End Sub

    ''' <summary>
    ''' ストレート (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Straight(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA199", DtlNInp(vbTab & "3000: "))
            plan.SetCount("BA200", DtlNInp(vbTab & "2500: "))
            plan.SetCount("BA201", DtlNInp(vbTab & "2000: "))
        End If
    End Sub

    ''' <summary>
    ''' キャップタイヤ (320).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub CapTire(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA181", DtlNInp(vbTab & "D16: "))
            plan.SetCount("BA183", DtlNInp(vbTab & "D10: "))
        End If
    End Sub

    ''' <summary>
    ''' ハンチ (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Haunch(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA208", DtlNInp(vbTab & "H200: "))
            plan.SetRebar("207", "660×曲（H300）×660", 2.9, DtlNInp(vbTab & "H300: "))
        End If
    End Sub

    ''' <summary>
    ''' コーナー(曲 135°).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Corner135deg(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA217", DtlNInp(vbTab & "D16: "))
            plan.SetCount("BA216", DtlNInp(vbTab & "D13: "))
            plan.SetCount("BA215", DtlNInp(vbTab & "D10: "))
        End If
    End Sub

    ''' <summary>
    ''' フック (D10).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub Hook(plan As WritePlan)
        plan.SetCount("BA192", DtlNInp(vbTab & "      795×160 : "))
        plan.SetCount("BA204", DtlNInp(vbTab & "      695×160 : "))
        plan.SetCount("BA189", DtlNInp(vbTab & "      595×160 : "))
        plan.SetRebar("205", "555×160　　フック付", 0.5, DtlNInp(vbTab & "      555×160 : "))
        plan.SetCount("BA191", DtlNInp(vbTab & "      455×160 : "))
        plan.SetRebar("214", "360×160　　フック付", 0.4, DtlNInp(vbTab & "      360×160 : "))
        plan.SetCount("BA206", DtlNInp(vbTab & "      260×160 : "))
        plan.SetCount("BA190", DtlNInp(vbTab & "      160×160 : "))
        plan.SetCount("BA188", DtlNInp(vbTab & "      435×250 : "))
        plan.SetCount("BA218", DtlNInp(vbTab & "溶接 (220× 85): "))
    End Sub

    ''' <summary>
    ''' コーナー3 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Corner3d(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetRebar("202", "750×690×390", 3, DtlNInp(vbTab & "右 (750×690×390): "))
            plan.SetRebar("203", "750×690×390", 3, DtlNInp(vbTab & "左 (750×690×390): "))
            plan.SetCount("BA193", DtlNInp(vbTab & "右 (750×460×390): "))
            plan.SetCount("BA194", DtlNInp(vbTab & "左 (750×460×390): "))
            plan.SetRebar("209", "750×240×390", 2.3, DtlNInp(vbTab & "右 (750×240×390): "))
        End If
    End Sub

    ''' <summary>
    ''' クランク3 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub Crank3d(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetRebar("196", "（クランク３右）", "750×920×460×390", 4.1, DtlNInp(vbTab & "右 (750×920×460×390): "))
            plan.SetRebar("197", "（クランク３左）", "750×920×460×390", 4.1, DtlNInp(vbTab & "左 (750×920×460×390): "))
        End If
    End Sub

    ''' <summary>
    ''' Ｍ型 (D16).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub MType(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetRebar("195", "（Ｍ型コーナー）", "390×460×460×390", 2.8, DtlNInp(vbTab & "390×460×460×390: "))
            plan.SetRebar("210", "（Ｍ型コーナー）", "390×460×690×390", 3.2, DtlNInp(vbTab & "390×460×690×390: "))
            plan.SetRebar("211", "（Ｍ型コーナー）", "390×690×690×390", 3.5, DtlNInp(vbTab & "390×690×690×390: "))
        End If
    End Sub

    ''' <summary>
    ''' 主筋補強 (D10).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    Friend Sub MainReinf(plan As WritePlan, chosen As Boolean)
        If chosen Then
            plan.SetCount("BA226", DtlNInp(vbTab & "    2000: "))
            plan.SetCount("BA225", DtlNInp(vbTab & "    1500: "))
            plan.SetCount("BA227", DtlNInp(vbTab & "500×1500: "))
        End If
    End Sub

    ''' <summary>
    ''' スラブ曲 (D13).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="unitSlab">Slab unit.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabBndg(plan As WritePlan, unitSlab As Boolean, truck2Ton As Boolean)
        If unitSlab Then
            If HdrYNQ(vbTab & vbTab & "スラブ曲 (D13): ") Then
                SlabBndgMain(plan, truck2Ton)
            End If
        Else
            HdrWrng(vbTab & vbTab & "スラブ曲 (D13)" & vbCrLf)
            SlabBndgMain(plan, truck2Ton)
        End If
    End Sub

    ''' <summary>
    ''' Slab bending main.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Private Sub SlabBndgMain(plan As WritePlan, truck2Ton As Boolean)
        If Not truck2Ton Then
            plan.SetCount("BA115", DtlNInp(vbTab & "250×5250    : "))
            plan.SetCount("BA116", DtlNInp(vbTab & "250×4750    : "))
        End If
        plan.SetCount("BA117", DtlNInp(vbTab & "250×4250    : "))
        plan.SetCount("BA118", DtlNInp(vbTab & "250×3750    : "))
        plan.SetCount("BA119", DtlNInp(vbTab & "250×3250    : "))
        plan.SetCount("BA120", DtlNInp(vbTab & "250×2750    : "))
        plan.SetCount("BA121", DtlNInp(vbTab & "250×2250    : "))
        plan.SetCount("BA122", DtlNInp(vbTab & "250×1750    : "))
        plan.SetCount("BA123", DtlNInp(vbTab & "250×1250    : "))
        plan.SetCount("BA124", DtlNInp(vbTab & "250× 750    : "))
        plan.SetRebar("125", "250×490×250", 1.1, DtlNInp(vbTab & "250× 490×250: "))
    End Sub

    ''' <summary>
    ''' スラブ直 (D13).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="unitSlab">Slab unit.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabStr(plan As WritePlan, unitSlab As Boolean, truck2Ton As Boolean)
        If unitSlab Then
            If HdrYNQ(vbTab & vbTab & "スラブ直 (D13): ") Then
                SlabStrMain(plan, truck2Ton)
            End If
        Else
            HdrWrng(vbTab & vbTab & "スラブ直 (D13)" & vbCrLf)
            SlabStrMain(plan, truck2Ton)
        End If
    End Sub

    ''' <summary>
    ''' Slab straight main.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Private Sub SlabStrMain(plan As WritePlan, truck2Ton As Boolean)
        If Not truck2Ton Then
            plan.SetCount("BA126", DtlNInp(vbTab & "5500: "))
            plan.SetCount("BA127", DtlNInp(vbTab & "5000: "))
        End If
        plan.SetCount("BA128", DtlNInp(vbTab & "4500: "))
        plan.SetCount("BA129", DtlNInp(vbTab & "4000: "))
        plan.SetCount("BA130", DtlNInp(vbTab & "3500: "))
        plan.SetCount("BA131", DtlNInp(vbTab & "3000: "))
        plan.SetCount("BA132", DtlNInp(vbTab & "2500: "))
        plan.SetCount("BA133", DtlNInp(vbTab & "2000: "))
        plan.SetCount("BA134", DtlNInp(vbTab & "1500: "))
        plan.SetCount("BA135", DtlNInp(vbTab & "1200: "))
        plan.SetCount("BA136", DtlNInp(vbTab & "1000: "))
        plan.SetCount("BA137", DtlNInp(vbTab & " 900: "))
    End Sub

    ''' <summary>
    ''' スラブ補強曲 (D10).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabReinfBndg(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA138", DtlNInp(vbTab & "250×5250: "))
                plan.SetCount("BA139", DtlNInp(vbTab & "250×4750: "))
            End If
            plan.SetCount("BA140", DtlNInp(vbTab & "250×4250: "))
            plan.SetCount("BA141", DtlNInp(vbTab & "250×3750: "))
            plan.SetCount("BA142", DtlNInp(vbTab & "250×3250: "))
            plan.SetCount("BA143", DtlNInp(vbTab & "250×2750: "))
            plan.SetCount("BA144", DtlNInp(vbTab & "250×2250: "))
            plan.SetCount("BA145", DtlNInp(vbTab & "250×1750: "))
            plan.SetCount("BA146", DtlNInp(vbTab & "250×1250: "))
            plan.SetCount("BA147", DtlNInp(vbTab & "250× 750: "))
        End If
    End Sub

    ''' <summary>
    ''' スラブ補強直 (D10).
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    ''' <param name="chosen">Selection.</param>
    ''' <param name="truck2Ton">2 ton truck.</param>
    Friend Sub SlabReinfStr(plan As WritePlan, chosen As Boolean, truck2Ton As Boolean)
        If chosen Then
            If Not truck2Ton Then
                plan.SetCount("BA148", DtlNInp(vbTab & "5500: "))
                plan.SetCount("BA149", DtlNInp(vbTab & "5000: "))
            End If
            plan.SetCount("BA150", DtlNInp(vbTab & "4500: "))
            plan.SetCount("BA151", DtlNInp(vbTab & "4000: "))
            plan.SetCount("BA152", DtlNInp(vbTab & "3500: "))
            plan.SetCount("BA153", DtlNInp(vbTab & "3000: "))
            plan.SetCount("BA154", DtlNInp(vbTab & "2500: "))
            plan.SetCount("BA155", DtlNInp(vbTab & "2000: "))
            plan.SetCount("BA156", DtlNInp(vbTab & "1500: "))
            plan.SetCount("BA157", DtlNInp(vbTab & "1000: "))
        End If
    End Sub

    ''' <summary>
    ''' 副資材リスト.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub Parts(plan As WritePlan)
        Dim name = $"{DtlSInp(vbTab & "邸名" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": ")}様邸"
        plan.SetText("BJ12", name)
        plan.SheetName = name
        ' Codes keep leading zeros; the delivery date is still read by Excel as a date
        plan.SetText("AD5", DtlSInp(vbTab & "邸名コード" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        plan.SetGeneral("BO2", DtlSInp(vbTab & "納品日" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        plan.SetText("BJ13", DtlSInp(vbTab & "住所" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        If DtlYNQ(vbTab & "運賃 (分納)" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": ") Then
            plan.SetNumber("BA272", 1)
        End If
        Dim curingShRingTree = DtlNInpDesc(vbTab & "養生シート輪木 (ｾｯﾄ)", vbTab & vbTab & vbTab & "[3.6×5.4]" & vbTab & vbTab)
        If curingShRingTree > 0 Then
            plan.SetNumber("BA249", curingShRingTree)
        Else
            plan.SetNumber("BA249", 1)
            plan.Clear("BF249")
            plan.Clear("CB249")
        End If
        plan.SetCount("BA237", DtlNInpDesc(vbTab & "フラットアンカーボルト (本)", vbTab & vbTab & "[M12×350]" & vbTab & vbTab))
        plan.SetCount("BA239", DtlNInpDesc(vbTab & "ホールダウンアンカーボルト (本)", vbTab & vbTab & "[M12×700]" & vbTab & vbTab))
        plan.SetCount("BA240", DtlNInpDesc(vbTab & "ホールダウンアンカーボルト (本)", vbTab & vbTab & "[M12×498]" & vbTab & vbTab))
        plan.SetCount("BA254", DtlNInpDesc(vbTab & "アンカーボルト M16 (本)", vbTab & vbTab & vbTab & "[M16×415]" & vbTab & vbTab))
        plan.SetCount("BA253", DtlNInpDesc(vbTab & "マグネット差筋アンカー D13 (ｾｯﾄ)", vbTab & "[直]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA252", DtlNInpDesc(vbTab & "マグネット差筋アンカー D13 (ｾｯﾄ)", vbTab & "[曲]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA248", DtlNInpDesc(vbTab & "給水用スリーブホルダー・D10用 (個)", vbTab & "[50ﾊﾟｲ]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA247", DtlNInpDesc(vbTab & "排水用スリーブホルダー・D10用 (個)", vbTab & "[50ﾊﾟｲ 75ﾊﾟｲﾖｳ]" & vbTab & vbTab))
        plan.SetCount("BA238", DtlNInpDesc(vbTab & "カットスクリュー・Ⅱ (袋)", vbTab & vbTab & "[M12ﾖｳ 50ｺｲﾘ]" & vbTab & vbTab))
        plan.SetCount("BA257", DtlNInp(vbTab & "カットスクリュー・Ⅱ専用ピット (個)" & vbTab & vbTab & vbTab & vbTab & ": "))
        plan.SetCount("BA242", DtlNInpDesc(vbTab & "グリッパーM12アンカー用 (箱)", vbTab & vbTab & "[TG1210D 50ｺ/ﾊｺ]" & vbTab))
        plan.SetCount("BA243", DtlNInpDesc(vbTab & "グリッパーM12アンカー用 (箱)", vbTab & vbTab & "[TG1213D 50ｺ/ﾊｺ]" & vbTab))
        plan.SetCount("BA244", DtlNInpDesc(vbTab & "グリッパーM12アンカー用 (箱)", vbTab & vbTab & "[TG1216D 50ｺ/ﾊｺ]" & vbTab))
        plan.SetCount("BA245", DtlNInpDesc(vbTab & "スペーサーブロック (個)", vbTab & vbTab & vbTab & "[H60・70・80]" & vbTab & vbTab))
        plan.SetCount("BA258", DtlNInpDesc(vbTab & "グリッパーM16アンカー用 (箱)", vbTab & vbTab & "[TG1610D 100ｺ/ﾊｺ]" & vbTab))
        plan.SetCount("BA259", DtlNInpDesc(vbTab & "グリッパーM16アンカー用 (箱)", vbTab & vbTab & "[TG1616D 100ｺ/ﾊｺ]" & vbTab))
        plan.SetCount("BA250", DtlNInp(vbTab & "Ｍ型鉄筋ベース (個)" & vbTab & vbTab & vbTab & vbTab & vbTab & vbTab & ": "))
        plan.SetCount("BA265", DtlNInpDesc(vbTab & "偏心用鉄筋ベース (個)", vbTab & vbTab & vbTab & "[280×160×60]" & vbTab & vbTab))
        plan.SetCount("BA256", DtlNInpDesc(vbTab & "防錆巾止め金具 W160用 (本)", vbTab & vbTab & "[Fﾊﾟﾈﾙ]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA267", DtlNInpDesc(vbTab & "防錆巾止め金具 W160用 (本)", vbTab & vbTab & "[200本入]" & vbTab & vbTab))
        plan.SetCount("BA264", DtlNInpDesc(vbTab & "アンカーボルトセット (ｾｯﾄ)", vbTab & vbTab & "[M18×380]" & vbTab & vbTab))
        plan.SetCount("BA266", DtlNInpDesc(vbTab & "止水板 (巻)", vbTab & vbTab & vbTab & vbTab & "[100×20M]" & vbTab & vbTab))
        plan.SetCount("BA268", DtlNInpDesc(vbTab & "らくらく天端ビス (箱)", vbTab & vbTab & vbTab & "[500コ入]" & vbTab & vbTab))
        plan.SetCount("BA269", DtlNInpDesc(vbTab & "結束線メッキ450 (ｹｰｽ)", vbTab & vbTab & vbTab & "[20kg]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA270", DtlNInpDesc(vbTab & "Ｕボルト (ｾｯﾄ)", vbTab & vbTab & vbTab & vbTab & "[M8]" & vbTab & vbTab & vbTab))
        ' Extend
        plan.SetCount("BA241", DtlNInpDesc(vbTab & "アンカーボルトセット (本)", vbTab & vbTab & "[M12×498]" & vbTab & vbTab))
        plan.SetCount("BA246", DtlNInpDesc(vbTab & "樹脂スペーサー (個)", vbTab & vbTab & vbTab & "[70×80 50ｺ/ﾊｺ]" & vbTab & vbTab))
        plan.SetCount("BA251", DtlNInpDesc(vbTab & "樹脂スペーサー改 (ｹｰｽ)", vbTab & vbTab & vbTab & "[300ｺｲﾘ/ｹｰｽ]" & vbTab & vbTab))
        plan.SetCount("BA255", DtlNInpDesc(vbTab & "アンカーボルトセット (本)", vbTab & vbTab & "[M16×417]" & vbTab & vbTab))
        plan.SetCount("BA260", DtlNInpDesc(vbTab & "スペーサーブロック (個)", vbTab & vbTab & vbTab & "[H60]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA261", DtlNInpDesc(vbTab & "スペーサーブロック (個)", vbTab & vbTab & vbTab & "[40・50・60]" & vbTab & vbTab))
        plan.SetCount("BA262", DtlNInpDesc(vbTab & "鉄筋スペーサー (個)", vbTab & vbTab & vbTab & "[60ﾖｳ]" & vbTab & vbTab & vbTab))
        plan.SetCount("BA263", DtlNInpDesc(vbTab & "鉄筋スペーサー (個)", vbTab & vbTab & vbTab & "[80ﾖｳ]" & vbTab & vbTab & vbTab))
    End Sub
End Module
