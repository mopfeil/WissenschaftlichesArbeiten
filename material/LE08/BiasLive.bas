Attribute VB_Name = "BiasLive"
'=============================================================================
' BiasLive - Live-Folien fuer LE 8 (Kognitive Verzerrungen)
'
'  1. Schachteln: Bias und Noise  (Strichliste, Schaetzungen als Punkte)
'  2. Bias-Rechner                (Bayes in Chancenform, Beispiel Mitbewohnerin)
'  3. Befund und Replikationen    (Bayes-Faktoren als Kette)
'
' Einbau (einmalig): Alt+F11 -> Datei -> Datei importieren -> diese Datei.
' Dann Makro "BiasEinrichten" ausfuehren (Alt+F8) und die Praesentation als
' PowerPoint-Praesentation mit Makros (.pptm) speichern.
' In der vollen Vorlesungs-PPTX liegt daneben StatistikLive.bas (LE 6);
' beide Module vertragen sich, jedes Einrichten-Makro verbindet alle Knoepfe.
'
' Die Makros finden ihre Formen ueber die Namen (Auswahlbereich, Alt+F10):
' boxFeld, boxDot01..80, boxMittel, boxMittelLab, boxBand, boxStrich, boxInfo,
' brFeld, brF1..5, brCh1..5, brBarGut/Bauch/Rech, brValGut/Bauch/Rech,
' brBand, brInfo, repFeld, repBar1..8, repPct1..8, repLab1..8, repInfo
' und die Knoepfe btn...
' Umlaute und Sonderzeichen werden ueber Platzhalter wie {ue} erzeugt,
' damit die Datei reines ASCII bleibt.
'=============================================================================
Option Explicit

Private Const VIOLETT As Long = 11941990    ' RGB(102, 56, 182)
Private Const VIOLETT_HELL As Long = 15251657 ' RGB(201, 184, 232)
Private Const CYAN As Long = 10125056       ' RGB(0, 127, 154)
Private Const GRAU As Long = 7566195        ' RGB(115, 115, 115)
Private Const GRAU_MITTEL As Long = 10921638 ' RGB(166, 166, 166)
Private Const BERNSTEIN As Long = 611252    ' RGB(180, 83, 9)

Private bereit As Boolean

' --- Schachteln ---------------------------------------------------------------
Private Const BOX_MAX As Long = 80
Private Const BOX_ACHSE As Double = 150     ' Achse 0 bis 150 g
Private boxWert(1 To 80) As Double
Private boxN As Long
Private boxJa As Long
Private boxNein As Long

' --- Bias-Rechner --------------------------------------------------------------
Private brA As Double                       ' Basisrate: a von 100
Private brGut As Double                     ' Bauchgefuehl in %
Private brTxt(1 To 5) As String
Private brX(1 To 5) As Double
Private brY(1 To 5) As Double
Private brAn(1 To 5) As Boolean

' --- Befund und Replikationen --------------------------------------------------
Private repA As Double                      ' Basisrate: a von 100
Private repF(1 To 7) As Double
Private repName(1 To 7) As String
Private repN As Long


'=============================================================================
' Einrichten: verbindet jeden Knopf "btn..." mit dem gleichnamigen Makro
'=============================================================================
Public Sub BiasEinrichten()
    Dim s As Slide, sh As Shape, n As Long
    For Each s In ActivePresentation.Slides
        For Each sh In s.Shapes
            If Left$(sh.Name, 3) = "btn" Then
                With sh.ActionSettings(ppMouseClick)
                    .Action = ppActionRunMacro
                    .Run = sh.Name
                End With
                n = n + 1
            End If
        Next sh
    Next s
    MsgBox T(n & " Kn{oe}pfe mit Makros verbunden." & vbCr & _
             "Jetzt als PowerPoint-Pr{ae}sentation mit Makros (.pptm) speichern."), vbInformation
End Sub


'=============================================================================
' Hilfsfunktionen
'=============================================================================
Private Sub Start()
    If Not bereit Then
        Randomize
        bereit = True
        BrBeispiel
        repA = 10
    End If
End Sub

' Ersetzt Platzhalter durch Unicode-Zeichen
Private Function T(ByVal s As String) As String
    s = Replace(s, "{ae}", ChrW(228))
    s = Replace(s, "{oe}", ChrW(246))
    s = Replace(s, "{ue}", ChrW(252))
    s = Replace(s, "{Ae}", ChrW(196))
    s = Replace(s, "{Oe}", ChrW(214))
    s = Replace(s, "{Ue}", ChrW(220))
    s = Replace(s, "{ss}", ChrW(223))
    s = Replace(s, "{mal}", ChrW(215))
    s = Replace(s, "{pfeil}", ChrW(8594))
    s = Replace(s, "{lq}", ChrW(8222))
    s = Replace(s, "{rq}", ChrW(8220))
    s = Replace(s, "{bis}", ChrW(8211))
    s = Replace(s, "{punkt}", ChrW(183))
    T = s
End Function

' Zahl mit Dezimalkomma und fester Stellenzahl
Private Function Z(ByVal x As Double, ByVal stellen As Long) As String
    If stellen = 0 Then
        Z = Format$(x, "0")
    Else
        Z = Replace(Format$(x, "0." & String$(stellen, "0")), ".", ",")
    End If
End Function

' Zahl mit bis zu zwei Nachkommastellen, ohne Nullen am Ende
Private Function ZK(ByVal x As Double) As String
    Dim s As String
    If x >= 100 Then
        s = Format$(x, "0")
    ElseIf x >= 10 Then
        s = Replace(Format$(x, "0.0"), ".", ",")
    Else
        s = Replace(Format$(x, "0.00"), ".", ",")
    End If
    If InStr(s, ",") > 0 Then
        Do While Right$(s, 1) = "0"
            s = Left$(s, Len(s) - 1)
        Loop
        If Right$(s, 1) = "," Then s = Left$(s, Len(s) - 1)
    End If
    ZK = s
End Function

' Prozent, gerundet
Private Function PZ(ByVal p As Double) As String
    PZ = Format$(100 * p, "0") & " %"
End Function

' Zahl aus Eingabe lesen (Komma oder Punkt); -1, wenn leer oder abgebrochen
Private Function Frage(ByVal text As String, ByVal titel As String, ByVal vorgabe As Double) As Double
    Dim s As String
    s = InputBox(T(text), T(titel), ZK(vorgabe))
    s = Trim$(Replace(s, ",", "."))
    If Len(s) = 0 Then
        Frage = -1
    Else
        Frage = Val(s)
    End If
End Function

Private Function Folie(ByVal formName As String) As Slide
    Dim s As Slide, sh As Shape
    For Each s In ActivePresentation.Slides
        For Each sh In s.Shapes
            If sh.Name = formName Then
                Set Folie = s
                Exit Function
            End If
        Next sh
    Next s
    MsgBox "Form '" & formName & "' nicht gefunden.", vbExclamation
End Function

' Schriftgrade sind fuer 16:9-Folien (960 pt breit) gewaehlt;
' in kleineren Foliensaetzen (volle Vorlesungs-PPTX) wird mitskaliert.
Private Function Massstab() As Single
    Massstab = ActivePresentation.PageSetup.SlideWidth / 960
End Function

Private Sub SetzeText(ByVal sh As Shape, ByVal kopf As String, ByVal rumpf As String)
    With sh.TextFrame.TextRange
        .Text = T(kopf) & vbCr & T(rumpf)
        .Font.Size = 13 * Massstab()
        .Font.Bold = msoFalse
        .Font.Color.RGB = RGB(34, 34, 34)
        .Paragraphs(1).Font.Size = 16 * Massstab()
        .Paragraphs(1).Font.Bold = msoTrue
        .Paragraphs(1).Font.Color.RGB = VIOLETT
    End With
End Sub

Private Sub Balken(ByVal sh As Shape, ByVal unten As Single, ByVal h As Single)
    If h < 0.5 Then h = 0.5
    sh.Height = h
    sh.Top = unten - h
End Sub

Private Sub Markiere(ByVal s As Slide, ByVal namen As Variant, ByVal aktiv As String)
    Dim i As Long
    For i = LBound(namen) To UBound(namen)
        If namen(i) = aktiv Then
            s.Shapes(namen(i)).Fill.ForeColor.RGB = VIOLETT
        Else
            s.Shapes(namen(i)).Fill.ForeColor.RGB = CYAN
        End If
    Next i
End Sub


'=============================================================================
' 1  Schachteln: Strichliste (Bias) und Streuung der Schaetzungen (Noise)
'=============================================================================
Public Sub btnBoxJa(): Start: boxJa = boxJa + 1: BoxZeichnen: End Sub
Public Sub btnBoxNein(): Start: boxNein = boxNein + 1: BoxZeichnen: End Sub

Public Sub btnBoxEingabe()
    Dim s As String, teile() As String, i As Long, v As Double, neu As Long
    Start
    s = InputBox(T("Gesch{ae}tztes Gewicht des Stapels in Gramm." & vbCr & _
                   "Mehrere Werte durch Leerzeichen trennen, z. B.: 80 120 65 90"), T("Sch{ae}tzungen eingeben"))
    If Len(Trim$(s)) = 0 Then Exit Sub
    s = Replace(s, ";", " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, ",", ".")
    teile = Split(s, " ")
    For i = LBound(teile) To UBound(teile)
        If Len(teile(i)) > 0 Then
            v = Val(teile(i))
            If v > 0 And boxN < BOX_MAX Then
                boxN = boxN + 1
                boxWert(boxN) = v
                neu = neu + 1
            End If
        End If
    Next i
    If boxN >= BOX_MAX Then MsgBox T("H{oe}chstens " & BOX_MAX & " Sch{ae}tzungen."), vbInformation
    BoxZeichnen
End Sub

' 20 erfundene Schaetzungen zum Ausprobieren (keine echten Daten)
Public Sub btnBoxBeispiel()
    Dim i As Long, v As Double, u1 As Double, u2 As Double
    Start
    For i = 1 To 20
        If boxN >= BOX_MAX Then Exit For
        u1 = Rnd(): u2 = Rnd()
        If u1 < 0.000001 Then u1 = 0.000001
        v = 85 + 30 * Sqr(-2 * Log(u1)) * Cos(6.28318530718 * u2)
        v = 5 * Int(v / 5 + 0.5)
        If v < 10 Then v = 10
        If v > 150 Then v = 150
        boxN = boxN + 1
        boxWert(boxN) = v
    Next i
    BoxZeichnen
End Sub

Public Sub btnBoxReset()
    Start
    boxN = 0: boxJa = 0: boxNein = 0
    BoxZeichnen
End Sub

Private Function BoxX(ByVal feld As Shape, ByVal g As Double) As Single
    If g < 0 Then g = 0
    If g > BOX_ACHSE Then g = BOX_ACHSE
    BoxX = feld.Left + feld.Width * g / BOX_ACHSE
End Function

Private Sub BoxZeichnen()
    Dim s As Slide, feld As Shape, d As Shape, i As Long, bin As Long, stapel(0 To 30) As Long
    Dim summe As Double, quad As Double, m As Double, sd As Double, lo As Double, hi As Double
    Dim kopf As String, rumpf As String, unten As Single, oben As Single
    Set s = Folie("boxFeld")
    If s Is Nothing Then Exit Sub
    Set feld = s.Shapes("boxFeld")
    unten = feld.Top + feld.Height
    s.Shapes("boxStrich").TextFrame.TextRange.Text = T("ja: " & boxJa & "   {punkt}   nein: " & boxNein)

    lo = 1E+30: hi = -1E+30
    For i = 1 To BOX_MAX
        Set d = s.Shapes("boxDot" & Format$(i, "00"))
        If i <= boxN Then
            bin = Int(boxWert(i) / 5)
            If bin < 0 Then bin = 0
            If bin > 30 Then bin = 30
            stapel(bin) = stapel(bin) + 1
            d.Left = BoxX(feld, boxWert(i)) - d.Width / 2
            oben = unten - stapel(bin) * d.Height * 1.05 - 1
            If oben < feld.Top Then oben = feld.Top
            d.Top = oben
            d.Visible = msoTrue
            summe = summe + boxWert(i)
            quad = quad + boxWert(i) * boxWert(i)
            If boxWert(i) < lo Then lo = boxWert(i)
            If boxWert(i) > hi Then hi = boxWert(i)
        Else
            d.Visible = msoFalse
        End If
    Next i

    If boxN >= 1 Then
        m = summe / boxN
        With s.Shapes("boxMittel")
            .Left = BoxX(feld, m) - .Width / 2
            .Visible = msoTrue
        End With
        With s.Shapes("boxMittelLab")
            .Left = BoxX(feld, m) + 3
            .Top = feld.Top + 24 * Massstab()
            .Visible = msoTrue
        End With
    Else
        s.Shapes("boxMittel").Visible = msoFalse
        s.Shapes("boxMittelLab").Visible = msoFalse
    End If
    If boxN >= 2 Then
        sd = (quad - boxN * m * m) / (boxN - 1)
        If sd < 0 Then sd = 0
        sd = Sqr(sd)
        With s.Shapes("boxBand")
            .Left = BoxX(feld, m - sd)
            .Width = BoxX(feld, m + sd) - BoxX(feld, m - sd) + 0.5
            .Visible = msoTrue
        End With
    Else
        s.Shapes("boxBand").Visible = msoFalse
    End If

    If boxN = 0 And boxJa + boxNein = 0 Then
        kopf = "Noch keine Daten."
        rumpf = "H{ae}nde z{ae}hlen und Sch{ae}tzungen eintippen."
    Else
        If boxJa + boxNein > 0 Then
            kopf = "Bias: " & PZ(boxJa / (boxJa + boxNein)) & " sp{ue}rten die einzelne schwerer"
        Else
            kopf = "Strichliste noch leer"
        End If
        If boxN = 0 Then
            rumpf = "Noch keine Sch{ae}tzungen eingetragen."
        ElseIf boxN = 1 Then
            rumpf = "1 Sch{ae}tzung: " & ZK(m) & " g (Waage 56 g)"
        Else
            rumpf = boxN & " Sch{ae}tzungen, Mittelwert " & Z(m, 0) & " g" & vbCr & _
                    "Abstand zur Waage (56 g): " & IIf(m >= 56, "+", "") & Z(m - 56, 0) & " g" & vbCr & _
                    "Noise: Standardabweichung " & Z(sd, 0) & " g" & vbCr & _
                    "Spannweite " & Z(lo, 0) & " {bis} " & Z(hi, 0) & " g"
        End If
    End If
    SetzeText s.Shapes("boxInfo"), kopf, rumpf
End Sub


'=============================================================================
' 2  Bias-Rechner: Chance nachher = a * G : b
'=============================================================================
Private Sub BrBeispiel()
    brA = 10: brGut = 80
    brTxt(1) = "antwortet auf meine Nachricht nur mit {lq}ok{rq}": brX(1) = 6: brY(1) = 3: brAn(1) = True
    brTxt(2) = "hat ihre Zimmert{ue}r zugemacht (macht sie fast immer)": brX(2) = 9: brY(2) = 9: brAn(2) = True
    brTxt(3) = "sagt beim Fr{ue}hst{ue}ck wenig": brX(3) = 6: brY(3) = 4: brAn(3) = True
    brTxt(4) = "bringt mir ungefragt einen Kaffee mit": brX(4) = 1: brY(4) = 4: brAn(4) = True
    brTxt(5) = "Antwort auf die direkte Frage: {lq}Nein, alles gut{rq}": brX(5) = 3: brY(5) = 9: brAn(5) = False
End Sub

Public Sub btnBrReset(): Start: BrBeispiel: BrZeichnen: End Sub

Public Sub btnBrLeer()
    Dim i As Long
    Start
    brA = 50: brGut = 50
    For i = 1 To 5
        brTxt(i) = "Beleg " & i & " (anklicken)"
        brX(i) = 5: brY(i) = 5: brAn(i) = False
    Next i
    BrZeichnen
End Sub

Public Sub btnBrA()
    Dim v As Double
    Start
    v = Frage("Basisrate (Au{ss}ensicht): Von 100 vergleichbaren F{ae}llen trifft H zu in a = ?" & vbCr & _
              "(zwischen 0 und 100, nicht genau 0 oder 100)", "Basisrate", brA)
    If v > 0 And v < 100 Then brA = v
    BrZeichnen
End Sub

Public Sub btnBrGut()
    Dim v As Double
    Start
    v = Frage("Bauchgef{ue}hl: Wie sicher sind Sie, dass H stimmt (in Prozent)?", "Bauchgef{ue}hl", brGut)
    If v >= 0 And v <= 100 Then brGut = v
    BrZeichnen
End Sub

Public Sub btnBrT1(): BrText 1: End Sub
Public Sub btnBrT2(): BrText 2: End Sub
Public Sub btnBrT3(): BrText 3: End Sub
Public Sub btnBrT4(): BrText 4: End Sub
Public Sub btnBrT5(): BrText 5: End Sub
Public Sub btnBrX1(): BrWert 1, True: End Sub
Public Sub btnBrX2(): BrWert 2, True: End Sub
Public Sub btnBrX3(): BrWert 3, True: End Sub
Public Sub btnBrX4(): BrWert 4, True: End Sub
Public Sub btnBrX5(): BrWert 5, True: End Sub
Public Sub btnBrY1(): BrWert 1, False: End Sub
Public Sub btnBrY2(): BrWert 2, False: End Sub
Public Sub btnBrY3(): BrWert 3, False: End Sub
Public Sub btnBrY4(): BrWert 4, False: End Sub
Public Sub btnBrY5(): BrWert 5, False: End Sub
Public Sub btnBrAn1(): Start: brAn(1) = Not brAn(1): BrZeichnen: End Sub
Public Sub btnBrAn2(): Start: brAn(2) = Not brAn(2): BrZeichnen: End Sub
Public Sub btnBrAn3(): Start: brAn(3) = Not brAn(3): BrZeichnen: End Sub
Public Sub btnBrAn4(): Start: brAn(4) = Not brAn(4): BrZeichnen: End Sub
Public Sub btnBrAn5(): Start: brAn(5) = Not brAn(5): BrZeichnen: End Sub

Private Sub BrText(ByVal i As Long)
    Dim s As String
    Start
    s = InputBox(T("Beleg " & i & ": Was haben Sie beobachtet?"), T("Beleg"), T(brTxt(i)))
    If Len(Trim$(s)) > 0 Then
        brTxt(i) = s
        brAn(i) = True
    End If
    BrZeichnen
End Sub

Private Sub BrWert(ByVal i As Long, ByVal istX As Boolean)
    Dim v As Double
    Start
    If istX Then
        v = Frage("Beleg " & i & ": Wenn H stimmt, s{ae}he ich das an x von 10 Tagen (F{ae}llen). x = ?", "x von 10", brX(i))
    Else
        v = Frage("Beleg " & i & ": Wenn H NICHT stimmt, s{ae}he ich das an y von 10 Tagen (F{ae}llen). y = ?", "y von 10", brY(i))
    End If
    If v >= 0 And v <= 10 Then
        If istX Then brX(i) = v Else brY(i) = v
        brAn(i) = True
    End If
    BrZeichnen
End Sub

Private Sub BrZeichnen()
    Dim s As Slide, feld As Shape, i As Long, x As Double, y As Double, f As Double
    Dim b As Double, g As Double, gb As Double, links As Double, p As Double, pb As Double
    Dim plo As Double, phi As Double, liste As String, kopf As String, rumpf As String, geklemmt As Boolean
    Dim gefuehl As Double, luecke As Long
    Set s = Folie("brFeld")
    If s Is Nothing Then Exit Sub
    Set feld = s.Shapes("brFeld")
    b = 100 - brA
    g = 1: gb = 1: links = brA

    For i = 1 To 5
        x = brX(i): y = brY(i)
        If x < 0.5 Then x = 0.5: geklemmt = True
        If y < 0.5 Then y = 0.5: geklemmt = True
        f = x / y
        s.Shapes("btnBrT" & i).TextFrame.TextRange.Text = T(brTxt(i))
        s.Shapes("btnBrX" & i).TextFrame.TextRange.Text = ZK(brX(i))
        s.Shapes("btnBrY" & i).TextFrame.TextRange.Text = ZK(brY(i))
        With s.Shapes("brF" & i).TextFrame.TextRange
            .Text = ChrW(215) & ZK(f)
            If f >= 0.8 And f <= 1.25 Then
                .Font.Color.RGB = BERNSTEIN
            ElseIf f > 1 Then
                .Font.Color.RGB = VIOLETT
            Else
                .Font.Color.RGB = CYAN
            End If
        End With
        If brAn(i) Then
            g = g * f
            links = links * f
            If f > 1 Then gb = gb * f
            If Len(liste) > 0 Then liste = liste & " {mal} "
            liste = liste & ZK(f)
            s.Shapes("brCh" & i).TextFrame.TextRange.Text = ZK(links) & " : " & ZK(b)
            s.Shapes("btnBrAn" & i).TextFrame.TextRange.Text = T("z{ae}hlt")
            s.Shapes("btnBrAn" & i).Fill.ForeColor.RGB = VIOLETT
        Else
            s.Shapes("brCh" & i).TextFrame.TextRange.Text = ChrW(8211)
            s.Shapes("btnBrAn" & i).TextFrame.TextRange.Text = "aus"
            s.Shapes("btnBrAn" & i).Fill.ForeColor.RGB = GRAU_MITTEL
        End If
    Next i

    p = brA * g / (brA * g + b)
    pb = gb / (gb + 1)
    plo = (brA / 2) * g / ((brA / 2) * g + b)
    phi = (2 * brA) * g / ((2 * brA) * g + b)
    gefuehl = brGut / 100

    ' Kopfknoepfe
    If brA <= 50 Then
        s.Shapes("btnBrA").TextFrame.TextRange.Text = T("a = " & ZK(brA) & " von 100  {pfeil}  Chance 1 : " & ZK(b / brA))
    Else
        s.Shapes("btnBrA").TextFrame.TextRange.Text = T("a = " & ZK(brA) & " von 100  {pfeil}  Chance " & ZK(brA / b) & " : 1")
    End If
    s.Shapes("btnBrGut").TextFrame.TextRange.Text = Z(brGut, 0) & " %"

    ' Balken
    BrBalken s, feld, "Gut", gefuehl
    BrBalken s, feld, "Bauch", pb
    BrBalken s, feld, "Rech", p
    With s.Shapes("brBand")
        .Left = feld.Left + feld.Width * plo
        .Width = feld.Width * (phi - plo) + 1
    End With

    ' Infokasten
    luecke = CLng(Format$(100 * gefuehl, "0")) - CLng(Format$(100 * p, "0"))
    kopf = "P = " & PZ(p) & "   (Bauchgef{ue}hl " & PZ(gefuehl) & ")"
    If Len(liste) = 0 Then liste = "1 (kein Beleg z{ae}hlt)"
    rumpf = "G = " & liste & " = " & ZK(g) & vbCr & _
            "Chance nachher: " & ZK(brA * g) & " : " & ZK(b) & vbCr & _
            "L{ue}cke: " & IIf(luecke > 0, "+", "") & luecke & " Prozentpunkte" & vbCr & _
            "Gegenprobe (halbe/doppelte Basisrate): " & PZ(plo) & " {bis} " & PZ(phi) & vbCr & _
            "Faktor bis 50 %: {mal}" & ZK(b / (brA * g))
    If geklemmt Then rumpf = rumpf & vbCr & "(Werte unter 0,5 als 0,5 gerechnet)"
    SetzeText s.Shapes("brInfo"), kopf, rumpf
End Sub

Private Sub BrBalken(ByVal s As Slide, ByVal feld As Shape, ByVal nm As String, ByVal p As Double)
    Dim w As Single
    w = feld.Width * p
    If w < 0.5 Then w = 0.5
    With s.Shapes("brBar" & nm)
        .Left = feld.Left
        .Width = w
    End With
    With s.Shapes("brVal" & nm)
        .Left = feld.Left + w + 3
        .TextFrame.TextRange.Text = PZ(p)
    End With
End Sub


'=============================================================================
' 3  Ein Befund und seine Replikationen
'=============================================================================
Public Sub btnRepB1(): Start: repA = 1: RepZeichnen: End Sub
Public Sub btnRepB10(): Start: repA = 10: RepZeichnen: End Sub
Public Sub btnRepB50(): Start: repA = 50: RepZeichnen: End Sub
Public Sub btnRepVorab(): RepNeu 0.35 / 0.05, "1 Ma{ss} vorab": End Sub
Public Sub btnRep12(): RepNeu 0.8 / (1 - 0.95 ^ 12), "1 von 12 Ma{ss}en": End Sub
Public Sub btnRepZeitung(): RepNeu 1, "Zeitung": End Sub
Public Sub btnRepJa(): RepNeu 0.8 / 0.05, "Replikation signifikant": End Sub
Public Sub btnRepNein(): RepNeu 0.2 / 0.95, "Replikation n. s.": End Sub

Public Sub btnRepZurueck()
    Start
    If repN > 0 Then repN = repN - 1
    RepZeichnen
End Sub

Public Sub btnRepReset()
    Start
    repN = 0: repA = 10
    RepZeichnen
End Sub

Private Sub RepNeu(ByVal f As Double, ByVal nm As String)
    Start
    If repN >= 7 Then
        MsgBox T("H{oe}chstens sieben Schritte. {lq}Schritt zur{ue}ck{rq} oder {lq}Zur{ue}cksetzen{rq}."), vbInformation
        Exit Sub
    End If
    repN = repN + 1
    repF(repN) = f
    repName(repN) = nm
    RepZeichnen
End Sub

Private Sub RepZeichnen()
    Dim s As Slide, feld As Shape, k As Long, unten As Single, hMax As Single
    Dim b As Double, links As Double, p As Double, bar As Shape, pct As Shape, lab As Shape
    Dim kette As String
    Set s = Folie("repFeld")
    If s Is Nothing Then Exit Sub
    Set feld = s.Shapes("repFeld")
    unten = feld.Top + feld.Height
    hMax = feld.Height * 0.85
    b = 100 - repA
    links = repA
    kette = ZK(repA) & " : " & ZK(b)
    Select Case repA
        Case 1: Markiere s, Array("btnRepB1", "btnRepB10", "btnRepB50"), "btnRepB1"
        Case 50: Markiere s, Array("btnRepB1", "btnRepB10", "btnRepB50"), "btnRepB50"
        Case Else: Markiere s, Array("btnRepB1", "btnRepB10", "btnRepB50"), "btnRepB10"
    End Select

    For k = 1 To 8
        Set bar = s.Shapes("repBar" & k)
        Set pct = s.Shapes("repPct" & k)
        Set lab = s.Shapes("repLab" & k)
        If k = 1 Or k - 1 <= repN Then
            If k = 1 Then
                lab.TextFrame.TextRange.Text = "vorher" & vbCr & "Basisrate"
                bar.Fill.ForeColor.RGB = GRAU_MITTEL
            Else
                links = links * repF(k - 1)
                kette = kette & " {mal} " & ZK(repF(k - 1))
                lab.TextFrame.TextRange.Text = T(repName(k - 1)) & vbCr & ChrW(215) & ZK(repF(k - 1))
                If k - 1 = repN Then
                    bar.Fill.ForeColor.RGB = VIOLETT
                Else
                    bar.Fill.ForeColor.RGB = VIOLETT_HELL
                End If
            End If
            p = links / (links + b)
            Balken bar, unten, CSng(hMax * p)
            pct.TextFrame.TextRange.Text = PZ(p)
            pct.Top = bar.Top - pct.Height
        Else
            Balken bar, unten, 0
            pct.TextFrame.TextRange.Text = ""
            lab.TextFrame.TextRange.Text = ""
        End If
    Next k

    p = links / (links + b)
    SetzeText s.Shapes("repInfo"), "P(Effekt ist echt) = " & PZ(p), _
              "Chance: " & kette & " = " & ZK(links) & " : " & ZK(b) & _
              "     (Chance nachher = Chance vorher {mal} Bayes-Faktoren)"
End Sub
