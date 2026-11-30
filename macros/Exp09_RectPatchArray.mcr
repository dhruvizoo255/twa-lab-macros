'#Language "WWB-COM"
Option Explicit

' =====================================================================
'  ECC-357  Transmission Line, Waveguide and Antenna Design Lab
'  CST Studio Suite (Microwave Studio) macro - built from the lab manual
'
'  HOW TO RUN
'    1. File > New Project > Microwave & RF/Optical > (any template) and
'       finish the wizard.  Leave the project EMPTY.  Save it (so the
'       text report is written next to the project).
'    2. Run this macro (Home > Macros, or paste it into the macro editor).
'
'  WHAT IT DOES
'    (1) designs the structure from the manual's specification,
'    (2) builds it in the history list (fully parametric),
'    (3) sets ports / boundaries / monitors / time-domain solver,
'    (4) simulates, (5) writes a report: analytical vs simulated results.
' =====================================================================

Const PI = 3.14159265358979
Const C0 = 299792458#
Const MU0 = 1.25663706212E-06
Const ETA0 = 376.730313668

Dim gRep As String

' ---------------------------------------------------------------------
'  String builders for history-list commands
' ---------------------------------------------------------------------
Function fQ(ByVal s As String) As String
    fQ = Chr(34) & s & Chr(34)
End Function

Function fP0(ByVal p As String) As String
    fP0 = " ." & p & vbLf
End Function

Function fP1(ByVal p As String, ByVal a As String) As String
    fP1 = " ." & p & " " & fQ(a) & vbLf
End Function

Function fP2(ByVal p As String, ByVal a As String, ByVal b As String) As String
    fP2 = " ." & p & " " & fQ(a) & ", " & fQ(b) & vbLf
End Function

Function fP3(ByVal p As String, ByVal a As String, ByVal b As String, ByVal c As String) As String
    fP3 = " ." & p & " " & fQ(a) & ", " & fQ(b) & ", " & fQ(c) & vbLf
End Function

Function fP4(ByVal p As String, ByVal a As String, ByVal b As String, ByVal c As String, ByVal d As String) As String
    fP4 = " ." & p & " " & fQ(a) & ", " & fQ(b) & ", " & fQ(c) & ", " & fQ(d) & vbLf
End Function

Function Num(ByVal x As Double) As String
    Num = Replace(CStr(x), ",", ".")
End Function

Function Confirm(ByVal t As String) As Boolean
    Confirm = (MsgBox(t, vbYesNo + vbQuestion, "ECC-357 TWA Lab") = vbYes)
End Function

' ---------------------------------------------------------------------
'  Model set-up helpers
' ---------------------------------------------------------------------
Sub SetUnits(ByVal fu As String)
    Dim s As String
    s = "With Units" & vbLf
    s = s & fP1("Geometry", "mm") & fP1("Frequency", fu) & fP1("Time", "ns")
    s = s & fP1("TemperatureUnit", "Kelvin") & fP1("Voltage", "V") & fP1("Current", "A")
    s = s & fP1("Resistance", "Ohm") & fP1("Conductance", "Siemens")
    s = s & fP1("Capacitance", "PikoF") & fP1("Inductance", "NanoH")
    s = s & "End With"
    AddToHistory "define units", s
End Sub

Sub Par(ByVal n As String, ByVal v As Double)
    StoreDoubleParameter n, v
End Sub

Sub MatDiel(ByVal nm As String, ByVal er As Double, ByVal td As Double, ByVal cr As String, ByVal cg As String, ByVal cb As String)
    Dim s As String
    s = "With Material" & vbLf
    s = s & fP0("Reset") & fP1("Name", nm) & fP1("Folder", "") & fP1("FrqType", "all") & fP1("Type", "Normal")
    s = s & fP2("SetMaterialUnit", "GHz", "mm")
    s = s & fP1("Epsilon", Num(er)) & fP1("Mu", "1.0") & fP1("Kappa", "0.0")
    s = s & fP1("TanD", Num(td)) & fP1("TanDFreq", "1.0") & fP1("TanDGiven", "True") & fP1("TanDModel", "ConstTanD")
    s = s & fP3("Colour", cr, cg, cb) & fP1("Wireframe", "False") & fP1("Transparency", "0")
    s = s & fP0("Create") & "End With"
    AddToHistory "define material: " & nm, s
End Sub

Sub MatMetal(ByVal nm As String, ByVal sg As Double)
    Dim s As String
    s = "With Material" & vbLf
    s = s & fP0("Reset") & fP1("Name", nm) & fP1("Folder", "") & fP1("FrqType", "all") & fP1("Type", "Lossy metal")
    s = s & fP2("SetMaterialUnit", "GHz", "mm")
    s = s & fP1("Mu", "1.0") & fP1("Sigma", Num(sg))
    s = s & fP3("Colour", "1.0", "0.8", "0.2") & fP1("Wireframe", "False") & fP1("Transparency", "0")
    s = s & fP0("Create") & "End With"
    AddToHistory "define material: " & nm, s
End Sub

Sub NewComp(ByVal c As String)
    AddToHistory "new component: " & c, "Component.New " & fQ(c)
End Sub

Sub AddBrick(ByVal nm As String, ByVal comp As String, ByVal mat As String, ByVal x1 As String, ByVal x2 As String, ByVal y1 As String, ByVal y2 As String, ByVal z1 As String, ByVal z2 As String)
    Dim s As String
    s = "With Brick" & vbLf
    s = s & fP0("Reset") & fP1("Name", nm) & fP1("Component", comp) & fP1("Material", mat)
    s = s & fP2("Xrange", x1, x2) & fP2("Yrange", y1, y2) & fP2("Zrange", z1, z2)
    s = s & fP0("Create") & "End With"
    AddToHistory "define brick: " & comp & ":" & nm, s
End Sub

' axis = "x" | "y" | "z" ;  h1,h2 = extent along the axis ;
' c1,c2 = centre coordinates in the two other directions (xy->x,y ; x->y,z ; y->x,z)
Sub AddCyl(ByVal nm As String, ByVal comp As String, ByVal mat As String, ByVal ax As String, ByVal ro As String, ByVal ri As String, ByVal h1 As String, ByVal h2 As String, ByVal c1 As String, ByVal c2 As String)
    Dim s As String
    s = "With Cylinder" & vbLf
    s = s & fP0("Reset") & fP1("Name", nm) & fP1("Component", comp) & fP1("Material", mat)
    s = s & fP1("OuterRadius", ro) & fP1("InnerRadius", ri) & fP1("Axis", ax)
    Select Case ax
    Case "z"
        s = s & fP2("Zrange", h1, h2) & fP1("Xcenter", c1) & fP1("Ycenter", c2)
    Case "x"
        s = s & fP2("Xrange", h1, h2) & fP1("Ycenter", c1) & fP1("Zcenter", c2)
    Case Else
        s = s & fP2("Yrange", h1, h2) & fP1("Xcenter", c1) & fP1("Zcenter", c2)
    End Select
    s = s & fP1("Segments", "0") & fP0("Create") & "End With"
    AddToHistory "define cylinder: " & comp & ":" & nm, s
End Sub

Sub SubSolid(ByVal a As String, ByVal b As String)
    AddToHistory "boolean subtract shapes: " & a & " - " & b, "Solid.Subtract " & fQ(a) & ", " & fQ(b)
End Sub

Sub SetBC(ByVal xmn As String, ByVal xmx As String, ByVal ymn As String, ByVal ymx As String, ByVal zmn As String, ByVal zmx As String)
    Dim s As String
    s = "With Boundary" & vbLf
    s = s & fP1("Xmin", xmn) & fP1("Xmax", xmx) & fP1("Ymin", ymn) & fP1("Ymax", ymx) & fP1("Zmin", zmn) & fP1("Zmax", zmx)
    s = s & fP1("Xsymmetry", "none") & fP1("Ysymmetry", "none") & fP1("Zsymmetry", "none")
    s = s & fP1("ApplyInAllDirections", "False") & "End With"
    AddToHistory "define boundaries", s
End Sub

' extra free space (mm) added around the structure's bounding box
Sub SetSpace(ByVal xmn As String, ByVal xmx As String, ByVal ymn As String, ByVal ymx As String, ByVal zmn As String, ByVal zmx As String)
    Dim s As String
    s = "With Background" & vbLf
    s = s & fP0("ResetBackground")
    s = s & fP1("XminSpace", xmn) & fP1("XmaxSpace", xmx) & fP1("YminSpace", ymn) & fP1("YmaxSpace", ymx)
    s = s & fP1("ZminSpace", zmn) & fP1("ZmaxSpace", zmx)
    s = s & fP1("ApplyInAllDirections", "False") & "End With"
    AddToHistory "define background", s
End Sub

Sub AddWGPort(ByVal pn As String, ByVal orient As String, full As Boolean, ByVal x1 As String, ByVal x2 As String, ByVal y1 As String, ByVal y2 As String, ByVal z1 As String, ByVal z2 As String, ByVal modes As String)
    Dim s As String
    s = "With Port" & vbLf
    s = s & fP0("Reset") & fP1("PortNumber", pn) & fP1("NumberOfModes", modes)
    s = s & " .AdjustPolarization False" & vbLf & fP1("PolarizationAngle", "0.0")
    s = s & fP1("ReferencePlaneDistance", "0") & fP1("TextSize", "50")
    If full Then
        s = s & fP1("Coordinates", "Full")
    Else
        s = s & fP1("Coordinates", "Free")
    End If
    s = s & fP1("Orientation", orient) & fP1("PortOnBound", "True") & fP1("ClipPickedPortToBound", "False")
    s = s & fP2("Xrange", x1, x2) & fP2("Yrange", y1, y2) & fP2("Zrange", z1, z2)
    s = s & fP2("XrangeAdd", "0.0", "0.0") & fP2("YrangeAdd", "0.0", "0.0") & fP2("ZrangeAdd", "0.0", "0.0")
    s = s & fP1("SingleEnded", "False") & fP0("Create") & "End With"
    AddToHistory "define port: " & pn, s
End Sub

Sub AddDiscPort(ByVal pn As String, ByVal zimp As String, ByVal x1 As String, ByVal y1 As String, ByVal z1 As String, ByVal x2 As String, ByVal y2 As String, ByVal z2 As String)
    Dim s As String
    s = "With DiscretePort" & vbLf
    s = s & fP0("Reset") & fP1("PortNumber", pn) & fP1("Type", "SParameter") & fP1("Label", "") & fP1("Folder", "")
    s = s & fP1("Impedance", zimp) & fP1("VoltagePortImpedance", "0.0") & fP1("Voltage", "1.0") & fP1("Current", "1.0")
    s = s & fP1("Monitor", "True") & fP1("Radius", "0.0")
    s = s & fP4("SetP1", "False", x1, y1, z1) & fP4("SetP2", "False", x2, y2, z2)
    s = s & fP1("InvertDirection", "False") & fP1("LocalCoordinates", "False") & fP1("Wire", "") & fP1("Position", "end1")
    s = s & fP0("Create") & "End With"
    AddToHistory "define discrete port: " & pn, s
End Sub

' ft = "Efield" | "Farfield" ; fv = frequency in project units
Sub AddMon(ByVal nm As String, ByVal ft As String, ByVal fv As String)
    Dim s As String
    s = "With Monitor" & vbLf
    s = s & fP0("Reset") & fP1("Name", nm) & fP1("Dimension", "Volume") & fP1("Domain", "Frequency") & fP1("FieldType", ft)
    s = s & fP1("MonitorValue", fv) & fP1("UseSubvolume", "False") & fP1("Coordinates", "Structure")
    s = s & fP0("Create") & "End With"
    AddToHistory "define monitor: " & nm, s
End Sub

Sub SetupSolver(ByVal fmin As String, ByVal fmax As String, ByVal norm50 As Boolean)
    Dim s As String
    AddToHistory "define frequency range", "Solver.FrequencyRange " & fQ(fmin) & ", " & fQ(fmax)
    s = "With Solver" & vbLf
    s = s & fP1("Method", "Hexahedral") & fP1("CalculationType", "TD-S")
    s = s & fP1("StimulationPort", "All") & fP1("StimulationMode", "All")
    s = s & fP1("SteadyStateLimit", "-40") & fP1("MeshAdaption", "False")
    If norm50 Then
        s = s & fP1("AutoNormImpedance", "False") & fP1("NormingImpedance", "50")
    Else
        s = s & fP1("AutoNormImpedance", "True")
    End If
    s = s & fP1("CalculateModesOnly", "False") & fP1("SParaSymmetry", "False")
    s = s & "End With"
    AddToHistory "set time domain solver parameters", s
End Sub

Function RunSolver() As Boolean
    RunSolver = Solver.Start
End Function

Sub ShowTree(ByVal p As String)
    On Error Resume Next
    SelectTreeItem p
    On Error GoTo 0
End Sub

' ---------------------------------------------------------------------
'  Report helpers
' ---------------------------------------------------------------------
Sub Rep(ByVal s As String)
    gRep = gRep & s & vbCrLf
End Sub

Sub FinishReport(ByVal tag As String)
    Dim p As String, fn As String
    On Error Resume Next
    p = GetProjectPath("Project")
    If p = "" Then p = Environ("TEMP")
    fn = p & "\" & tag & "_report.txt"
    Open fn For Output As #1
    Print #1, gRep
    Close #1
    ReportInformationToWindow gRep
    On Error GoTo 0
    MsgBox gRep & vbCrLf & "Report file: " & fn, vbInformation, tag
End Sub

' ---------------------------------------------------------------------
'  Math helpers
' ---------------------------------------------------------------------
Function Atan2(y As Double, x As Double) As Double
    If x > 0# Then
        Atan2 = Atn(y / x)
    ElseIf x < 0# Then
        If y >= 0# Then
            Atan2 = Atn(y / x) + PI
        Else
            Atan2 = Atn(y / x) - PI
        End If
    Else
        If y > 0# Then
            Atan2 = PI / 2#
        ElseIf y < 0# Then
            Atan2 = -PI / 2#
        Else
            Atan2 = 0#
        End If
    End If
End Function

Function ACosF(ByVal x As Double) As Double
    If x > 0.999999 Then x = 0.999999
    If x < -0.999999 Then x = -0.999999
    ACosF = PI / 2# - Atn(x / Sqr(1# - x * x))
End Function

Function BesJ1(ByVal x As Double) As Double
    Dim s As Double, t As Double, m As Long
    t = x / 2#
    s = t
    For m = 1 To 25
        t = -t * (x / 2#) ^ 2 / (m * (m + 1))
        s = s + t
    Next m
    BesJ1 = s
End Function

' feed-point radius (from patch centre) giving input resistance Zt for a
' circular patch with edge resistance Redge  (cavity model, TM11)
Function InsetRadius(ByVal Zt As Double, ByVal Redge As Double, ByVal ae As Double) As Double
    Dim lo As Double, hi As Double, md As Double, k As Double, r As Double, i As Long
    k = 1.8412 / ae
    lo = 0#
    hi = ae
    For i = 1 To 60
        md = (lo + hi) / 2#
        r = Redge * (BesJ1(k * md) / BesJ1(1.8412)) ^ 2
        If r < Zt Then
            lo = md
        Else
            hi = md
        End If
    Next i
    InsetRadius = (lo + hi) / 2#
End Function

' ---- microstrip (Hammerstad-Jensen, zero thickness) ----
Function MsEeff(ByVal u As Double, ByVal er As Double) As Double
    If u <= 1# Then
        MsEeff = (er + 1#) / 2# + (er - 1#) / 2# * (1# / Sqr(1# + 12# / u) + 0.04 * (1# - u) ^ 2)
    Else
        MsEeff = (er + 1#) / 2# + (er - 1#) / 2# / Sqr(1# + 12# / u)
    End If
End Function

Function MsZ0(ByVal u As Double, ByVal er As Double) As Double
    Dim ee As Double
    ee = MsEeff(u, er)
    If u <= 1# Then
        MsZ0 = 60# / Sqr(ee) * Log(8# / u + u / 4#)
    Else
        MsZ0 = 120# * PI / (Sqr(ee) * (u + 1.393 + 0.667 * Log(u + 1.444)))
    End If
End Function

' returns W/h for a requested Z0
Function MsWidth(ByVal Z0t As Double, ByVal er As Double) As Double
    Dim A As Double, B As Double, u As Double
    A = Z0t / 60# * Sqr((er + 1#) / 2#) + (er - 1#) / (er + 1#) * (0.23 + 0.11 / er)
    u = 8# * Exp(A) / (Exp(2# * A) - 2#)
    If u > 2# Then
        B = 377# * PI / (2# * Z0t * Sqr(er))
        u = 2# / PI * (B - 1# - Log(2# * B - 1#) + (er - 1#) / (2# * er) * (Log(B - 1#) + 0.39 - 0.61 / er))
    End If
    MsWidth = u
End Function

' ---- complex arithmetic ----
Sub CMul(ar As Double, ai As Double, br As Double, bi As Double, ByRef cr As Double, ByRef ci As Double)
    cr = ar * br - ai * bi
    ci = ar * bi + ai * br
End Sub

Sub CDiv(ar As Double, ai As Double, br As Double, bi As Double, ByRef cr As Double, ByRef ci As Double)
    Dim d As Double
    d = br * br + bi * bi
    cr = (ar * br + ai * bi) / d
    ci = (ai * br - ar * bi) / d
End Sub

Sub CSqrt(ar As Double, ai As Double, ByRef cr As Double, ByRef ci As Double)
    Dim m As Double, t As Double
    m = Sqr(ar * ar + ai * ai)
    t = (m + ar) / 2#
    If t < 0# Then t = 0#
    cr = Sqr(t)
    t = (m - ar) / 2#
    If t < 0# Then t = 0#
    ci = Sqr(t)
    If ai < 0# Then ci = -ci
End Sub

' ---------------------------------------------------------------------
'  Result extraction
' ---------------------------------------------------------------------
Function GetS(ByVal nm As String, ByVal f0 As Double, ByRef re As Double, ByRef im As Double) As Boolean
    Dim r As Object, n As Long, i As Long, best As Long, d As Double, dm As Double
    On Error GoTo fail
    Set r = Result1DComplex("1D Results\S-Parameters\" & nm)
    n = r.GetN
    dm = 1E+30
    For i = 0 To n - 1
        d = Abs(r.GetX(i) - f0)
        If d < dm Then
            dm = d
            best = i
        End If
    Next i
    re = r.GetYRe(best)
    im = r.GetYIm(best)
    GetS = True
    Exit Function
fail:
    GetS = False
End Function

Function SdB(r As Object, ByVal i As Long) As Double
    Dim m As Double
    m = Sqr(r.GetYRe(i) ^ 2 + r.GetYIm(i) ^ 2)
    If m < 0.000000000001 Then m = 0.000000000001
    SdB = 20# * Log(m) / Log(10#)
End Function

' gamma = alpha + j*beta of a uniform line of length Lm [m] from S11/S21
' (Nicolson-Ross-Weir type extraction: independent of the port reference impedance)
Function LineGamma(ByVal s11r As Double, ByVal s11i As Double, ByVal s21r As Double, ByVal s21i As Double, ByVal Lm As Double, ByVal betaExp As Double, ByRef alpha As Double, ByRef beta As Double) As Boolean
    Dim ar As Double, ai As Double, br As Double, bi As Double
    Dim nr As Double, ni As Double, dr As Double, di As Double
    Dim kr As Double, ki As Double, qr As Double, qi As Double
    Dim g1r As Double, g1i As Double, gr As Double, gi As Double
    Dim sr As Double, si As Double, pr As Double, pq As Double
    Dim tr As Double, ti As Double, m As Double, b0 As Double, kk As Double

    CMul s11r, s11i, s11r, s11i, ar, ai
    CMul s21r, s21i, s21r, s21i, br, bi
    If Sqr(s11r * s11r + s11i * s11i) < 0.000000001 Then
        gr = 0#
        gi = 0#
    Else
        nr = ar - br + 1#
        ni = ai - bi
        dr = 2# * s11r
        di = 2# * s11i
        CDiv nr, ni, dr, di, kr, ki
        CMul kr, ki, kr, ki, ar, ai
        ar = ar - 1#
        CSqrt ar, ai, qr, qi
        g1r = kr + qr
        g1i = ki + qi
        If Sqr(g1r * g1r + g1i * g1i) > 1# Then
            CDiv 1#, 0#, g1r, g1i, gr, gi
        Else
            gr = g1r
            gi = g1i
        End If
    End If
    sr = s11r + s21r
    si = s11i + s21i
    CMul sr, si, gr, gi, pr, pq
    dr = 1# - pr
    di = -pq
    nr = sr - gr
    ni = si - gi
    CDiv nr, ni, dr, di, tr, ti
    m = Sqr(tr * tr + ti * ti)
    If m < 0.000000000001 Then
        LineGamma = False
        Exit Function
    End If
    alpha = -Log(m) / Lm
    b0 = -Atan2(ti, tr) / Lm
    kk = Int((betaExp - b0) * Lm / (2# * PI) + 0.5)
    beta = b0 + 2# * PI * kk / Lm
    LineGamma = True
End Function

Sub AnalyseLine(ByVal s11n As String, ByVal s21n As String, ByVal f0 As Double, ByVal Lm As Double, ByVal betaExp As Double, ByRef alpha As Double, ByRef beta As Double, ByRef ok As Boolean)
    Dim a1 As Double, a2 As Double, b1 As Double, b2 As Double
    ok = False
    If Not GetS(s11n, f0, a1, a2) Then Exit Sub
    If Not GetS(s21n, f0, b1, b2) Then Exit Sub
    ok = LineGamma(a1, a2, b1, b2, Lm, betaExp, alpha, beta)
End Sub

Sub ReportGamma(ByVal alA As Double, ByVal beA As Double, ByVal ok As Boolean, ByVal alS As Double, ByVal beS As Double)
    Rep "gamma (analytical) = " & Format(alA, "0.0000") & " + j" & Format(beA, "0.000") & "   [Np/m , rad/m]"
    If ok Then
        Rep "gamma (CST)        = " & Format(alS, "0.0000") & " + j" & Format(beS, "0.000") & "   [Np/m , rad/m]"
        Rep "beta difference    = " & Format(100# * (beS - beA) / beA, "0.00") & " %"
    Else
        Rep "gamma (CST)        : could not be extracted automatically - read S11/S21 in the result tree"
    End If
End Sub

Sub S11Summary(ByVal nm As String)
    Dim r As Object, n As Long, i As Long, best As Long, lo As Long, hi As Long
    Dim db As Double, dbmin As Double, mag As Double, vs As Double, fres As Double, bw As Double
    On Error GoTo fail
    Set r = Result1DComplex("1D Results\S-Parameters\" & nm)
    n = r.GetN
    dbmin = 1E+30
    For i = 0 To n - 1
        db = SdB(r, i)
        If db < dbmin Then
            dbmin = db
            best = i
        End If
    Next i
    fres = r.GetX(best)
    lo = best
    hi = best
    Do While lo > 0
        If SdB(r, lo - 1) > -10# Then Exit Do
        lo = lo - 1
    Loop
    Do While hi < n - 1
        If SdB(r, hi + 1) > -10# Then Exit Do
        hi = hi + 1
    Loop
    mag = Exp(dbmin / 20# * Log(10#))
    vs = (1# + mag) / (1# - mag)
    Rep "Simulated S11 minimum : " & Format(dbmin, "0.0") & " dB at " & Format(fres, "0.000") & " (project frequency unit)"
    Rep "VSWR at resonance     : " & Format(vs, "0.00")
    If dbmin <= -10# Then
        bw = r.GetX(hi) - r.GetX(lo)
        Rep "-10 dB bandwidth      : " & Format(bw, "0.000") & "   (" & Format(r.GetX(lo), "0.000") & " ... " & Format(r.GetX(hi), "0.000") & ")"
    Else
        Rep "S11 never reaches -10 dB - tune the geometry (see README, 'Tuning')."
    End If
    Exit Sub
fail:
    Rep "(S11 could not be read from the result tree - open 1D Results > S-Parameters manually)"
End Sub

' =====================================================================
'  Experiment-specific part follows
' =====================================================================

' ---------------------------------------------------------------------
'  VSWR curve (1D Results > VSWR) and cutoff indicator
' ---------------------------------------------------------------------
Sub AddVSWRCurve(ByVal sname As String)
    Dim r As Object, v As Object, n As Long, i As Long, m As Double, vmin As Double, vs As Double, fmn As Double
    On Error GoTo fail
    Set r = Result1DComplex("1D Results\S-Parameters\" & sname)
    n = r.GetN
    Set v = Result1D("")
    v.Initialize n
    vmin = 1E+30
    For i = 0 To n - 1
        m = Sqr(r.GetYRe(i) ^ 2 + r.GetYIm(i) ^ 2)
        If m > 0.999999 Then m = 0.999999
        vs = (1# + m) / (1# - m)
        v.SetXY i, r.GetX(i), vs
        If vs < vmin Then
            vmin = vs
            fmn = r.GetX(i)
        End If
    Next i
    v.Xlabel "Frequency"
    v.Ylabel "VSWR"
    v.Title "VSWR"
    v.Save "VSWR.sig"
    v.AddToTree "1D Results\VSWR"
    Rep "VSWR curve                : 1D Results > VSWR   (minimum " & Format(vmin, "0.00") & " at " & Format(fmn, "0.000") & ")"
    Exit Sub
fail:
    Rep "(VSWR curve could not be created automatically - compute (1+|S11|)/(1-|S11|) in Post-Processing)"
End Sub

' first frequency (project unit) where |S| rises through thr dB; linear interpolation
Function FreqCrossing(ByVal nm As String, ByVal thr As Double, ByRef fx As Double) As Boolean
    Dim r As Object, n As Long, i As Long, d0 As Double, d1 As Double
    On Error GoTo fail
    Set r = Result1DComplex("1D Results\S-Parameters\" & nm)
    n = r.GetN
    For i = 1 To n - 1
        d0 = SdB(r, i - 1)
        d1 = SdB(r, i)
        If d0 < thr And d1 >= thr Then
            fx = r.GetX(i - 1) + (thr - d0) / (d1 - d0) * (r.GetX(i) - r.GetX(i - 1))
            FreqCrossing = True
            Exit Function
        End If
    Next i
fail:
    FreqCrossing = False
End Function

' ---------------------------------------------------------------------
'  EXPERIMENT 9 : 2x1 RECTANGULAR MICROSTRIP PATCH ARRAY             (CO4)
'  Built from the manual's CST figure (page 30):
'     substrate 80 x 60 mm, two 20 x 20 mm patches, centre spacing 40 mm,
'     inset notch: 7.5 mm deep, 0.5 mm gaps, feed branches 2.38 mm wide,
'     horizontal bus 42.38 mm long (2.38 mm wide) 17.62 mm above the bottom edge,
'     patches start 30 mm above the bottom edge, input line from the bottom edge.
'     The manual's S11 minimum is -14.09 dB at 4.927 GHz.
'  NOT given in the manual: substrate material.  20 mm patches resonating at
'  4.93 GHz fit er = 2.2, h = 1.6 mm (RT/duroid 5880 class), so that is used.
'  Change er / td / h below if your lab uses another substrate.
' ---------------------------------------------------------------------
Sub Main
    Dim i As Long, xp As String, nm As String
    Dim f0 As Double, er As Double, td As Double, h As Double, tc As Double
    Dim lam0 As Double, Wp As Double, Lp As Double, ee As Double, dL As Double, fest As Double
    Dim Wsub As Double, Lsub As Double, dsp As Double, gp As Double, Wl As Double, y0 As Double
    Dim yb As Double, yp As Double, Wf As Double, q As Double, zs As Double

    If Not Confirm("Experiment 9: 2x1 rectangular patch array." & vbCrLf & "Run this macro in a NEW, EMPTY Microwave Studio project?") Then Exit Sub

    f0 = 4.93
    er = 2.2
    td = 0.0009
    h = 1.6
    tc = 0.035
    Wp = 20#          ' mm  (manual)
    Lp = 20#          ' mm  (manual)
    Wsub = 80#        ' mm  (manual)
    Lsub = 60#        ' mm  (manual)
    dsp = 40#         ' mm  patch centre spacing (from the manual figure)
    gp = 0.5          ' mm  notch gap (manual)
    Wl = 2.38         ' mm  feed-branch / bus width (manual)
    y0 = 7.5          ' mm  inset depth (manual)
    yb = 17.62        ' mm  bus lower edge above the bottom edge (manual)
    yp = 30#          ' mm  patch lower edge (from the manual figure)

    ' ----- analytical cross-check -----
    lam0 = C0 / (f0 * 1E9) * 1000#
    ee = (er + 1#) / 2# + (er - 1#) / 2# / Sqr(1# + 12# * h / Wp)
    dL = 0.412 * h * ((ee + 0.3) * (Wp / h + 0.264)) / ((ee - 0.258) * (Wp / h + 0.8))
    fest = C0 / (2# * (Lp + 2# * dL) * 0.001 * Sqr(ee)) / 1E9
    Wf = MsWidth(50#, er) * h                        ' 50-Ohm input line
    q = lam0 / 4#
    zs = q
    If 7# * h > zs Then zs = 7# * h

    ' ----- model -----
    SetUnits "GHz"
    Par "h_sub", h
    Par "t_cu", tc
    Par "W_patch", Wp
    Par "L_patch", Lp
    Par "W_in", Wf
    Par "W_line", Wl
    Par "y_inset", y0
    Par "g_notch", gp
    Par "d_sp", dsp
    Par "y_bus", yb
    Par "y_patch", yp
    Par "W_sub", Wsub
    Par "L_sub", Lsub
    Par "fmin", 3#
    Par "fmax", 7#

    MatDiel "Duroid_lossy", er, td, "0.9", "0.8", "0.5"

    NewComp "array"
    AddBrick "ground", "array", "PEC", "-W_sub/2", "W_sub/2", "0", "L_sub", "-t_cu", "0"
    AddBrick "substrate", "array", "Duroid_lossy", "-W_sub/2", "W_sub/2", "0", "L_sub", "0", "h_sub"
    AddBrick "input_line", "array", "PEC", "-W_in/2", "W_in/2", "0", "y_bus+W_line", "h_sub", "h_sub+t_cu"
    AddBrick "bus", "array", "PEC", "-(d_sp/2+W_line/2)", "d_sp/2+W_line/2", "y_bus", "y_bus+W_line", "h_sub", "h_sub+t_cu"
    For i = 1 To 2
        If i = 1 Then
            xp = "(-d_sp/2)"
        Else
            xp = "(d_sp/2)"
        End If
        nm = CStr(i)
        AddBrick "radiator" & nm, "array", "PEC", xp & "-W_patch/2", xp & "+W_patch/2", "y_patch", "y_patch+L_patch", "h_sub", "h_sub+t_cu"
        AddBrick "notch" & nm, "array", "PEC", xp & "-(W_line/2+g_notch)", xp & "+(W_line/2+g_notch)", "y_patch-0.1", "y_patch+y_inset", "h_sub-0.01", "h_sub+t_cu+0.01"
        SubSolid "array:radiator" & nm, "array:notch" & nm
        AddBrick "stub" & nm, "array", "PEC", xp & "-W_line/2", xp & "+W_line/2", "y_bus", "y_patch+y_inset", "h_sub", "h_sub+t_cu"
    Next i

    SetSpace Num(q), Num(q), "0", Num(q), Num(q), Num(zs)
    SetBC "open", "open", "electric", "open", "open", "open"
    AddWGPort "1", "ymin", False, "-(W_in/2+5*h_sub)", "W_in/2+5*h_sub", "0", "0", "-t_cu", "7*h_sub", "1"
    AddMon "farfield (f=" & Num(f0) & ")", "Farfield", Num(f0)
    SetupSolver "fmin", "fmax", True

    If Not RunSolver() Then
        MsgBox "The solver did not finish - see the CST message window.", vbExclamation
        Exit Sub
    End If
    ShowTree "1D Results\S-Parameters\S1,1"

    Rep "EXPERIMENT 9 : 2x1 RECTANGULAR MICROSTRIP PATCH ARRAY"
    Rep "substrate assumed: er = " & Format(er, "0.0") & ", tand = " & Format(td, "0.0000") & ", h = " & Format(h, "0.0") & " mm  (manual does not state it)"
    Rep "------------------------------------------------------------"
    Rep "Patch " & Format(Wp, "0.0") & " x " & Format(Lp, "0.0") & " mm, spacing " & Format(dsp, "0.0") & " mm (" & Format(dsp / lam0, "0.00") & " lambda0)"
    Rep "Single-patch estimate of the resonance (cavity/line model) = " & Format(fest, "0.00") & " GHz"
    Rep "Feed: branches/bus " & Format(Wl, "0.00") & " mm wide, inset " & Format(y0, "0.0") & " mm, gap " & Format(gp, "0.0") & " mm, 50-Ohm input line " & Format(Wf, "0.00") & " mm"
    Rep "substrate / ground = " & Format(Wsub, "0.0") & " x " & Format(Lsub, "0.0") & " mm"
    S11Summary "S1,1"
    AddVSWRCurve "S1,1"
    Rep "Manual's result: S11 = -14.09 dB at 4.927 GHz."
    Rep "Radiation pattern: Farfields > farfield (f=" & Num(f0) & ") [1]"
    FinishReport "Exp09_RectPatchArray"
End Sub
