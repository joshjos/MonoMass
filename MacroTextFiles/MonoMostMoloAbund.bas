Option Explicit

Private Const MAXSHIFT As Long = 50
Private Const C13_SHIFT As Double = 1.0033548378

'=========================================================
'
' MassCalculator
' This replaces MonoMass and MolWeight functions and is not compatible
'
' Mode = "MONO" -> Monoisotopic Mass
' Mode = "MOST" -> Most Abundant Mass
' Mode = "MOLO" -> Molecular Weight
'
' Examples:
'
' =MassCalculator("C84H119ClFN17O20S2","MONO")
' =MassCalculator("C84H119ClFN17O20S2","MOST")
' =MassCalculator("C84H119ClFN17O20S2","MOLO")
' =MassCalculator(A1,"MONO")
' =MassCalculator(A1,"MOST")
' =MassCalculator(A1,"MOLO")
'
'=========================================================
Public Function MassCalculator( _
    ByVal Formula As String, _
    Optional ByVal Mode As String = "MOST") As Variant

    Dim Mono As Double
    Dim PeakShift As Long
    Dim PeakAbundance As Double
    Dim BestAbundance As Double
    Dim i As Long

    On Error GoTo ErrorHandler

    Mono = MonoMass(Formula)

    Select Case UCase$(Trim$(Mode))

        Case "MONO", "MONOISOTOPIC"
            MassCalculator = Mono

        Case "MOLO", "MW", "MOLWEIGHT", "MOLECULARWEIGHT"
            MassCalculator = MolecularWeight(Formula)

        Case "MOST", "ABUNDANT", "BASEPEAK"

            BestAbundance = -1#

            For i = 0 To MAXSHIFT

                PeakAbundance = FormulaRelativeAbundance(Formula, i)

                If PeakAbundance > BestAbundance Then
                    BestAbundance = PeakAbundance
                    PeakShift = i
                End If

            Next i

            MassCalculator = Mono + PeakShift * C13_SHIFT

        Case Else
            MassCalculator = CVErr(xlErrValue)

    End Select

    Exit Function

ErrorHandler:
    MassCalculator = CVErr(xlErrValue)

End Function

'=========================================================
' FORMULA ABUNDANCE
'
' Returns actual abundance (%) for a specified mass shift
'
' =FormulaAbundance(A1,0)
' =FormulaAbundance(A1,1)
' =FormulaAbundance(A1,2)
'=========================================================
Public Function FormulaAbundance( _
    ByVal Formula As String, _
    ByVal PeakShift As Long) As Double

    FormulaAbundance = _
        FormulaAbsoluteAbundance(Formula, PeakShift)

End Function

'=========================================================
' FORMULA NORMAL ABUNDANCE
'
' Returns abundance relative to the base peak
' Most abundant isotope = 100
'
' =FormulaNormalAbundance(A1,0)
' =FormulaNormalAbundance(A1,1)
'=========================================================
Public Function FormulaNormalAbundance( _
    ByVal Formula As String, _
    ByVal PeakShift As Long) As Double

    FormulaNormalAbundance = _
        FormulaRelativeAbundance(Formula, PeakShift)

End Function

'=========================================================
' MONOISOTOPIC MASS
'=========================================================
Private Function MonoMass(ByVal Formula As String) As Double

    Dim Pos As Long
    Dim Elem As String
    Dim Count As Long

    Pos = 1

    Do While Pos <= Len(Formula)

        Elem = ParseElement(Formula, Pos)
        Count = ParseCount(Formula, Pos)

        MonoMass = MonoMass + _
                   Count * MonoMassElement(Elem)

    Loop

End Function

Private Function MonoMassElement(ByVal Elem As String) As Double

    Select Case UCase$(Elem)

        Case "H": MonoMassElement = 1.00782503223
        Case "C": MonoMassElement = 12#
        Case "N": MonoMassElement = 14.00307400443
        Case "O": MonoMassElement = 15.99491461957
        Case "P": MonoMassElement = 30.97376199842
        Case "S": MonoMassElement = 31.9720711744
        Case "F": MonoMassElement = 18.99840316273
        Case "CL": MonoMassElement = 34.968852682
        Case "BR": MonoMassElement = 78.9183376
        Case "I": MonoMassElement = 126.9044719
        Case "NA": MonoMassElement = 22.989769282
        Case "MG": MonoMassElement = 23.985041697
        Case "K": MonoMassElement = 38.963706486
        Case "CA": MonoMassElement = 39.962590863

        Case Else
            Err.Raise vbObjectError + 1000, , _
                      "Unknown element: " & Elem

    End Select

End Function

'=========================================================
' MOLECULAR WEIGHT
'=========================================================
Private Function MolecularWeight(ByVal Formula As String) As Double

    Dim Pos As Long
    Dim Elem As String
    Dim Count As Long

    Pos = 1

    Do While Pos <= Len(Formula)

        Elem = ParseElement(Formula, Pos)
        Count = ParseCount(Formula, Pos)

        MolecularWeight = MolecularWeight + _
                          Count * AverageMassElement(Elem)

    Loop

End Function

Private Function AverageMassElement(ByVal Elem As String) As Double

    Select Case UCase$(Elem)

        Case "H": AverageMassElement = 1.00794
        Case "C": AverageMassElement = 12.0107
        Case "N": AverageMassElement = 14.0067
        Case "O": AverageMassElement = 15.9994
        Case "P": AverageMassElement = 30.973761998
        Case "S": AverageMassElement = 32.065
        Case "F": AverageMassElement = 18.998403163
        Case "CL": AverageMassElement = 35.453
        Case "BR": AverageMassElement = 79.904
        Case "I": AverageMassElement = 126.90447
        Case "NA": AverageMassElement = 22.98976928
        Case "MG": AverageMassElement = 24.305
        Case "K": AverageMassElement = 39.0983
        Case "CA": AverageMassElement = 40.078

        Case Else
            Err.Raise vbObjectError + 1001, , _
                      "Unknown element: " & Elem

    End Select

End Function

'=========================================================
' RELATIVE ABUNDANCE
'=========================================================
Private Function FormulaRelativeAbundance( _
    ByVal Formula As String, _
    ByVal PeakShift As Long) As Double

    Dim Dist(0 To MAXSHIFT) As Double
    Dim NewDist(0 To MAXSHIFT) As Double
    Dim Iso(0 To MAXSHIFT) As Double

    Dim Pos As Long
    Dim Elem As String
    Dim Count As Long
    Dim Atom As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long
    Dim MaxPeak As Double

    Dist(0) = 1#
    Pos = 1

    Do While Pos <= Len(Formula)

        Elem = ParseElement(Formula, Pos)
        Count = ParseCount(Formula, Pos)

        For i = 0 To MAXSHIFT
            Iso(i) = GetIsotopeAbundance(Elem, i)
        Next i

        For Atom = 1 To Count

            For i = 0 To MAXSHIFT
                NewDist(i) = 0#
            Next i

            For i = 0 To MAXSHIFT

                If Dist(i) > 0 Then

                    For j = 0 To MAXSHIFT - i

                        If Iso(j) > 0 Then

                            NewDist(i + j) = _
                                NewDist(i + j) + _
                                Dist(i) * Iso(j)

                        End If

                    Next j

                End If

            Next i

            For k = 0 To MAXSHIFT
                Dist(k) = NewDist(k)
            Next k

        Next Atom

    Loop

    For i = 0 To MAXSHIFT

        If Dist(i) > MaxPeak Then
            MaxPeak = Dist(i)
        End If

    Next i

    If MaxPeak = 0 Then Exit Function

    FormulaRelativeAbundance = _
        Dist(PeakShift) / MaxPeak * 100#

End Function

'=========================================================
' ABSOLUTE ABUNDANCE
'
' Returns actual probability (%) without
' normalisation to the base peak.
'=========================================================
Private Function FormulaAbsoluteAbundance( _
    ByVal Formula As String, _
    ByVal PeakShift As Long) As Double

    Dim Dist(0 To MAXSHIFT) As Double
    Dim NewDist(0 To MAXSHIFT) As Double
    Dim Iso(0 To MAXSHIFT) As Double

    Dim Pos As Long
    Dim Elem As String
    Dim Count As Long

    Dim Atom As Long
    Dim i As Long
    Dim j As Long
    Dim k As Long

    Dist(0) = 1#

    Pos = 1

    Do While Pos <= Len(Formula)

        Elem = ParseElement(Formula, Pos)
        Count = ParseCount(Formula, Pos)

        For i = 0 To MAXSHIFT
            Iso(i) = GetIsotopeAbundance(Elem, i)
        Next i

        For Atom = 1 To Count

            For i = 0 To MAXSHIFT
                NewDist(i) = 0#
            Next i

            For i = 0 To MAXSHIFT

                If Dist(i) > 0 Then

                    For j = 0 To MAXSHIFT - i

                        If Iso(j) > 0 Then

                            NewDist(i + j) = _
                                NewDist(i + j) + _
                                Dist(i) * Iso(j)

                        End If

                    Next j

                End If

            Next i

            For k = 0 To MAXSHIFT
                Dist(k) = NewDist(k)
            Next k

        Next Atom

    Loop

    FormulaAbsoluteAbundance = _
        Dist(PeakShift) * 100#

End Function

'=========================================================
' ISOTOPE ABUNDANCES
'=========================================================
Private Function GetIsotopeAbundance( _
    ByVal Element As String, _
    ByVal Shift As Long) As Double

    Select Case UCase$(Element)

        Case "H"
            If Shift = 0 Then GetIsotopeAbundance = 0.999885
            If Shift = 1 Then GetIsotopeAbundance = 0.000115

        Case "C"
            If Shift = 0 Then GetIsotopeAbundance = 0.9893
            If Shift = 1 Then GetIsotopeAbundance = 0.0107

        Case "N"
            If Shift = 0 Then GetIsotopeAbundance = 0.99632
            If Shift = 1 Then GetIsotopeAbundance = 0.00368

        Case "O"
            If Shift = 0 Then GetIsotopeAbundance = 0.99757
            If Shift = 1 Then GetIsotopeAbundance = 0.00038
            If Shift = 2 Then GetIsotopeAbundance = 0.00205

        Case "P"
            If Shift = 0 Then GetIsotopeAbundance = 1#

        Case "F"
            If Shift = 0 Then GetIsotopeAbundance = 1#

        Case "I"
            If Shift = 0 Then GetIsotopeAbundance = 1#

        Case "S"
            If Shift = 0 Then GetIsotopeAbundance = 0.9499
            If Shift = 1 Then GetIsotopeAbundance = 0.0075
            If Shift = 2 Then GetIsotopeAbundance = 0.0425
            If Shift = 4 Then GetIsotopeAbundance = 0.0001

        Case "CL"
            If Shift = 0 Then GetIsotopeAbundance = 0.7578
            If Shift = 2 Then GetIsotopeAbundance = 0.2422

        Case "BR"
            If Shift = 0 Then GetIsotopeAbundance = 0.5069
            If Shift = 2 Then GetIsotopeAbundance = 0.4931

        Case "NA"
            If Shift = 0 Then GetIsotopeAbundance = 1#

        Case "MG"
            If Shift = 0 Then GetIsotopeAbundance = 0.7899
            If Shift = 1 Then GetIsotopeAbundance = 0.1
            If Shift = 2 Then GetIsotopeAbundance = 0.1101

        Case "K"
            If Shift = 0 Then GetIsotopeAbundance = 0.932581
            If Shift = 1 Then GetIsotopeAbundance = 0.000117
            If Shift = 2 Then GetIsotopeAbundance = 0.067302

        Case "CA"
            If Shift = 0 Then GetIsotopeAbundance = 0.96941
            If Shift = 2 Then GetIsotopeAbundance = 0.00647
            If Shift = 3 Then GetIsotopeAbundance = 0.00135
            If Shift = 4 Then GetIsotopeAbundance = 0.02086
            If Shift = 6 Then GetIsotopeAbundance = 0.00004
            If Shift = 8 Then GetIsotopeAbundance = 0.00187

    End Select

End Function

'=========================================================
' FORMULA PARSER
'=========================================================
Private Function ParseElement( _
    ByVal Formula As String, _
    ByRef Pos As Long) As String

    Dim Result As String

    Result = Mid$(Formula, Pos, 1)
    Pos = Pos + 1

    If Pos <= Len(Formula) Then

        If Mid$(Formula, Pos, 1) Like "[a-z]" Then
            Result = Result & Mid$(Formula, Pos, 1)
            Pos = Pos + 1
        End If

    End If

    ParseElement = Result

End Function

Private Function ParseCount( _
    ByVal Formula As String, _
    ByRef Pos As Long) As Long

    Dim Num As String

    Do While Pos <= Len(Formula)

        If Mid$(Formula, Pos, 1) Like "[0-9]" Then
            Num = Num & Mid$(Formula, Pos, 1)
            Pos = Pos + 1
        Else
            Exit Do
        End If

    Loop

    If Num = "" Then
        ParseCount = 1
    Else
        ParseCount = CLng(Num)
    End If

End Function
