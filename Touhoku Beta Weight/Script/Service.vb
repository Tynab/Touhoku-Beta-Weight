Friend Module Service
    ''' <summary>
    ''' Weight Touhoku Beta.
    ''' </summary>
    ''' <param name="plan">Cells to write.</param>
    Friend Sub WtTouhokuBeta(plan As WritePlan)
        ' Fare
        Dim truck2Ton = HdrYNQ(vbTab & vbTab & "運賃 (2トン車): ")
        Fare(plan, truck2Ton)
        ' Unit GL-300
        Dim gl300 = HdrYNQ(vbTab & vbTab & "外周深GL-300: ")
        Unit300(plan, gl300)
        ' Unit GL-150
        HdrWrng(vbTab & vbTab & "外周/内周GL-150" & vbCrLf)
        Unit150(plan)
        ' Unit GL-300/+30
        Unit300Cut(plan, HdrYNQ(vbTab & vbTab & "外周深GL-300/+30: "))
        ' Unit GL-400
        Unit400(plan, HdrYNQ(vbTab & vbTab & "外周深GL-400: "))
        ' Unit GL-500
        Unit500(plan, HdrYNQ(vbTab & vbTab & "外周深GL-500: "))
        ' Unit GL-500/+30
        Unit500Cut(plan, HdrYNQ(vbTab & vbTab & "外周深GL-500/+30: "))
        ' Unit GL-600
        Unit600(plan, HdrYNQ(vbTab & vbTab & "外周深GL-600: "))
        ' Unit GL-700
        Unit700(plan, HdrYNQ(vbTab & vbTab & "外周深GL-700: "))
        ' Unit Garage GL-300
        Unit300Gar(plan, HdrYNQ(vbTab & vbTab & "ガレージ外周GL-300: "))
        ' Slab unit
        Dim unitSlab = HdrYNQ(vbTab & vbTab & "スラブユニット: ")
        SlabUnit(plan, unitSlab)
        ' Electric water heater
        ElecWtrHtr(plan, HdrNInp(vbTab & vbTab & "電気温水器: "))
        ' Sleeve
        Sleeve(plan, gl300, unitSlab)
        ' Straight joint
        HdrWrng(vbTab & vbTab & "ストレート" & vbCrLf)
        JtStr(plan)
        ' Corner joint
        HdrWrng(vbTab & vbTab & "コーナー" & vbCrLf)
        JtCor(plan)
        ' Long corner
        LongCor(plan, HdrYNQ(vbTab & vbTab & "ロングコーナー: "))
        ' Edge
        Edge(plan, HdrYNQ(vbTab & vbTab & "端部 (D16): "))
        ' Crank
        Crank(plan, HdrYNQ(vbTab & vbTab & "クランク: "))
        ' U type
        plan.SetCount("BA182", HdrNInp(vbTab & vbTab & "コ型 (D16[750×920×750]): "))
        ' Island
        Island(plan, HdrYNQ(vbTab & vbTab & "島 (D16): "))
        ' Straight
        Straight(plan, HdrYNQ(vbTab & vbTab & "ストレート (D16): "))
        ' Cap tire
        CapTire(plan, HdrYNQ(vbTab & vbTab & "キャップタイヤ (320): "))
        ' Haunch
        Haunch(plan, HdrYNQ(vbTab & vbTab & "ハンチ (D16): "))
        ' Corner 135 degree
        Corner135deg(plan, HdrYNQ(vbTab & vbTab & "コーナー(曲 135°): "))
        ' Hook
        HdrWrng(vbTab & vbTab & "フック (D10)" & vbCrLf)
        Hook(plan)
        ' Corner 3D
        Corner3d(plan, HdrYNQ(vbTab & vbTab & "コーナー3 (D16): "))
        ' Crank 3D
        Crank3d(plan, HdrYNQ(vbTab & vbTab & "クランク3 (D16): "))
        ' U type 3D
        plan.SetRebar("198", "（コノ字３右）", "750×920×460×390", 4.1, HdrNInp(vbTab & vbTab & "コ型3右 (D16[750×920×460×390]): "))
        ' M type
        MType(plan, HdrYNQ(vbTab & vbTab & "M型 (D16): "))
        ' Bending 135 degree
        plan.SetRebar("213", "750×曲（H80）×460×750", 3.4, HdrNInp(vbTab & vbTab & "曲 (135°[D16{750×H80×460×750}]): "))
        ' Main reinforcement
        MainReinf(plan, HdrYNQ(vbTab & vbTab & "主筋補強 (D10): "))
        ' Slab bending
        SlabBndg(plan, unitSlab, truck2Ton)
        ' Slab straight
        SlabStr(plan, unitSlab, truck2Ton)
        ' Slab reinforcement bending
        SlabReinfBndg(plan, HdrYNQ(vbTab & vbTab & "スラブ補強曲 (D10): "), truck2Ton)
        ' Slab reinforcement straight
        SlabReinfStr(plan, HdrYNQ(vbTab & vbTab & "スラブ補強直 (D10): "), truck2Ton)
        ' Parts
        HdrWrng(vbTab & vbTab & "副資材リスト" & vbCrLf)
        Parts(plan)
    End Sub
End Module
