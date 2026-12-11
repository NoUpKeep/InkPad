'=====================================================================
'  InkPad v0.6.1  -  a Windows 2000 WordPad-style word processor
'  For QB64 Phoenix Edition 3.4 or later (uses the built-in native
'  file dialogs and message boxes). Single file, no libraries.
'
'  Files: Rich Text (.rtf) and plain text (.txt)
'  Settings are kept in InkPad.ini next to the program.
'=====================================================================
$Resize:On

$ExeIcon:'InkPad.ico'

DefLng A-Z

Const APPNAME = "InkPad"
Const APPVER = "0.6.1"
Const PADL = 8
Const PADR = 8
Const PADT = 2
Const MAXSLOT = 200
Const PRSCALE = 3
Const MAXUNDO = 40
Const MAXCTL = 40
Const RECSZ = 26
Const MAXFACE = 999

Type ChT
    c As Long
    f As Long
    sz As Long
    st As Long
    co As Long
    al As Long
    li As Long
    ri As Long
    fi As Long
    bu As Long
    tb As Long
End Type

Type LnT
    s As Long
    e As Long
    y As Long
    h As Long
    ac As Long
    x0 As Long
    bx As Long
    w As Long
    tb As Long
End Type

Type SlotT
    face As Long
    sz As Long
    sty As Long
    hnd As Long
    fh As Long
    ac As Long
    fakeB As Long
End Type

Type RECTW
    rl As Long
    rt As Long
    rr As Long
    rb As Long
End Type

Type PTW
    px As Long
    py As Long
End Type

Type MONINFO
    cb As Long
    ml As Long
    mt As Long
    mr As Long
    mbt As Long
    wl As Long
    wt As Long
    wr As Long
    wbt As Long
    fl As Long
End Type

' Windows calls used for the Windows 2000 title bar and window frame
Declare Dynamic Library "user32"
    Function GetWindowLongA& (ByVal hw As _Offset, ByVal nIndex As Long)
    Function SetWindowLongA& (ByVal hw As _Offset, ByVal nIndex As Long, ByVal dwNewLong As Long)
    Function SetWindowPos& (ByVal hw As _Offset, ByVal hAfter As _Offset, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal wFlags As _Unsigned Long)
    Function ShowWindow& (ByVal hw As _Offset, ByVal nCmdShow As Long)
    Function GetWindowRect& (ByVal hw As _Offset, ByVal lpRect As _Offset)
    Function GetCursorPos& (ByVal lpPoint As _Offset)
    Function GetAsyncKeyState% (ByVal vKey As Long)
    Function MonitorFromWindow%& (ByVal hw As _Offset, ByVal dwFlags As _Unsigned Long)
    Function GetMonitorInfoA& (ByVal hMon As _Offset, ByVal lpmi As _Offset)
    Function IsIconic& (ByVal hw As _Offset)
    Function MonitorFromRect%& (ByVal lprc As _Offset, ByVal dwFlags As _Unsigned Long)
    Function IsClipboardFormatAvailable& (ByVal uFormat As _Unsigned Long)
    Function GetClipboardSequenceNumber~&
    Function OpenClipboard& (ByVal hw As _Offset)
    Function CloseClipboard&
    Function GetClipboardData%& (ByVal uFormat As _Unsigned Long)
    Function RegisterClipboardFormatA~& (lpszFormat As String)
End Declare

Declare Dynamic Library "kernel32"
    Function GlobalLock%& (ByVal hMem As _Offset)
    Function GlobalUnlock& (ByVal hMem As _Offset)
    Function GlobalSize~& (ByVal hMem As _Offset)
End Declare

'--- document -------------------------------------------------------
ReDim Shared Doc(0 To 4095) As ChT
Dim Shared nC As Long
ReDim Shared Ln(0 To 1023) As LnT
Dim Shared nL As Long, docH As Long, docMaxW As Long

'--- fonts ----------------------------------------------------------
Dim Shared Slot(1 To MAXSLOT) As SlotT
Dim Shared nSlot As Long
Dim Shared cwT(1 To MAXSLOT, 0 To 255) As Long
Dim Shared faceName$(1 To MAXFACE)
Dim Shared faceFile$(1 To MAXFACE, 0 To 3)
Dim Shared quietErr As Long, errFlag As Long, openMax As Long, openMaxPending As Long
Dim Shared nFace As Long, defFace As Long, courFace As Long
Dim Shared fontDir$, pathSep$
Dim Shared uiFont As Long, uiBold As Long, uiFH As Long
Dim Shared cpU(128 To 159) As Long

'--- images / screen ------------------------------------------------
Dim Shared measImg As Long, docImg As Long, scrImg As Long
Dim Shared dithV As Long, dithH As Long, dithB As Long
Dim Shared scrW As Long, scrH As Long

'--- colours --------------------------------------------------------
Dim Shared cFace As _Unsigned Long, cShadow As _Unsigned Long, cDark As _Unsigned Long
Dim Shared cWhite As _Unsigned Long, cBlack As _Unsigned Long, cHi As _Unsigned Long
Dim Shared cTip As _Unsigned Long

'--- editor state ---------------------------------------------------
Dim Shared caret As Long, anchor As Long, caretEOL As Long, stickyX As Long
Dim Shared scrollX As Long, scrollY As Long
Dim Shared needLayout As Long, needRender As Long, wantCaret As Long
Dim Shared insF As Long, insSz As Long, insSt As Long, insCo As Long, insLock As Long
Dim Shared modified As Long, docPath$, lastOp As Long, lastTypePos As Long
Dim Shared wrapMode As Long, unitMode As Long
Dim Shared showTB As Long, showFB As Long, showRuler As Long, showSB As Long
Dim Shared statusMsg$, hitEOL As Long, quitApp As Long, exitPending As Long
Dim Shared blinkT As Double
Dim Shared caretX As Long, caretY As Long, caretH As Long, caretLine As Long

'--- layout of the window -------------------------------------------
Dim Shared menuH As Long, tbY As Long, tbH As Long, fbY As Long, fbH As Long
Dim Shared rulY As Long, rulH As Long, docY As Long, sbY As Long, sbH As Long
Dim Shared viewL As Long, viewT As Long, viewW As Long, viewH As Long, hasH As Long

'--- find / undo / clipboard / settings ----------------------------
Dim Shared docText$, docTextOK As Long
Dim Shared undoS$(1 To MAXUNDO), undoCar(1 To MAXUNDO) As Long, nUndo As Long
Dim Shared clipRich$, clipPlain$, clipHas As Long, clipSeq As _Unsigned Long
Dim Shared clipImgData$, clipImgFmt As Long, clipDiag$
Dim Shared clipT As Double
Dim Shared findStr$, replStr$, findCase As Long, findWord As Long
Dim Shared recent$(1 To 4), iniPath$

'--- mouse ----------------------------------------------------------
Dim Shared mx As Long, my As Long, mb1 As Long, mb2 As Long, mbOld1 As Long, mbOld2 As Long
Dim Shared mPress As Long, mRel As Long, mPress2 As Long, mWheel As Long

'--- menus ----------------------------------------------------------
Dim Shared mTitle$(1 To 8), menuX(1 To 8) As Long, menuW(1 To 8) As Long, nMenu As Long
Dim Shared miMenu(1 To 90) As Long, miLabel$(1 To 90), miKey$(1 To 90), miId(1 To 90) As Long
Dim Shared miHelp$(1 To 90), nMi As Long, ctxX As Long, ctxY As Long

'--- toolbar / format bar ------------------------------------------
Dim Shared bX(1 To 40) As Long, bY(1 To 40) As Long, bW(1 To 40) As Long, bH(1 To 40) As Long
Dim Shared bId(1 To 40) As Long, bIcon(1 To 40) As Long, bTip$(1 To 40), nBtn As Long
Dim Shared sepX(1 To 20) As Long, sepY(1 To 20) As Long, nSep As Long
Dim Shared cbFontX As Long, cbFontW As Long, cbSizeX As Long, cbSizeW As Long
Dim Shared cbScrX As Long, cbScrW As Long, cbY As Long
Dim Shared hoverBtn As Long, pressBtn As Long
Dim Shared hoverT As Double
Dim Shared iconImg(1 To 24) As Long, iconDis(1 To 24) As Long
Dim Shared iconRow$(1 To 24, 1 To 16)
Dim Shared palName$(0 To 15), palRGB(0 To 15) As Long

'--- interaction ----------------------------------------------------
Dim Shared dragSel As Long, rulerDrag As Long, sbDrag As Long, sbDragOff As Long, sbPart As Long
Dim Shared sbRepeatT As Double, lastClickT As Double
Dim Shared clickCount As Long, lastClickX As Long, lastClickY As Long, curCursor As Long
Dim Shared popItem$(0 To MAXFACE), popCol(0 To MAXFACE) As Long

'--- dialogs --------------------------------------------------------
Dim Shared dlgTitle$, dlgX As Long, dlgY As Long, dlgW As Long, dlgH As Long
Dim Shared nCtl As Long, dlgFocus As Long, dlgBg As Long, dlgDbl As Long, dlgPress As Long
Dim Shared dlgDrag As Long, dlgDX As Long, dlgDY As Long, dlgLastItem As Long
Dim Shared dlgLastT As Double
Dim Shared dk(1 To MAXCTL) As Long, dx1(1 To MAXCTL) As Long, dy1(1 To MAXCTL) As Long
Dim Shared dw(1 To MAXCTL) As Long, dh(1 To MAXCTL) As Long, dt$(1 To MAXCTL)
Dim Shared dv(1 To MAXCTL) As Long, dg(1 To MAXCTL) As Long, did(1 To MAXCTL) As Long
Dim Shared den(1 To MAXCTL) As Long, dtop(1 To MAXCTL) As Long, dcar(1 To MAXCTL) As Long
Dim Shared dall(1 To MAXCTL) As Long, ddef(1 To MAXCTL) As Long
Dim Shared dl$(1 To MAXCTL, 0 To MAXFACE), dn(1 To MAXCTL) As Long
Dim Shared fdFace As Long, fdSz As Long, fdSt As Long, fdCo As Long

'--- RTF reader state -----------------------------------------------
Dim Shared rpF As Long, rpFs As Long, rpSt As Long, rpCo As Long, rpSkip As Long, rpDest As Long
Dim Shared rpUc As Long, rpSkipCh As Long, rpStar As Long, rpDeff As Long, rpBin As Long
Dim Shared rpAl As Long, rpLi As Long, rpRi As Long, rpFi As Long, rpBu As Long
Dim Shared rpFName$, rpFNum As Long, rpR As Long, rpG As Long, rpB As Long
Dim Shared fmN(0 To 299) As Long, fmFace(0 To 299) As Long, nfm As Long
Dim Shared ctab(0 To 299) As Long, nct As Long

'--- page setup / printing ------------------------------------------
Dim Shared gScale As Long, printMode As Long, rulerWrap As Long, drawH As Long
Dim Shared pgPaper As Long, pgLand As Long, pgML As Long, pgMR As Long, pgMT As Long, pgMB As Long
Dim Shared paperName$(1 To 6), paperW(1 To 6) As Long, paperH(1 To 6) As Long
ReDim Shared PLn(0 To 1023) As LnT
Dim Shared nPL As Long, nPages As Long
ReDim Shared pgFirst(0 To 255) As Long, pgLast(0 To 255) As Long
Dim Shared winImg As Long, winW As Long, winH As Long, fw As Long, capH As Long
Dim Shared cliX As Long, cliY As Long, useFrame As Long, wantFrame As Long, isMax As Long, startMax As Long
Dim Shared hwnd As _Offset, isWin As Long
Dim Shared normX As Long, normY As Long, normW As Long, normH As Long
Dim Shared fmDrag As Long, fmDir As Long, fmBtn As Long, fmOffX As Long, fmOffY As Long
Dim Shared fmSX As Long, fmSY As Long, fmSW As Long, fmSH As Long, fmCX As Long, fmCY As Long
Dim Shared tgtX As Long, tgtY As Long, tgtW As Long, tgtH As Long, rmx As Long, rmy As Long
Dim Shared capClickT As Double, repairT As Double, repairUntil As Double
Dim Shared rcWin As RECTW, ptCur As PTW, monI As MONINFO, rcTmp As RECTW
ReDim Shared tabSet$(0 To 63)
Dim Shared nTabSet As Long, curTb As Long, curTbScale As Long, nCurTab As Long, appendTb As Long
Dim Shared curTabPx(1 To 32) As Long, rpTabs$, tabBase$
Const MAXPIC = 500
Dim Shared picImg(1 To MAXPIC) As Long, picPW(1 To MAXPIC) As Long, picPH(1 To MAXPIC) As Long
Dim Shared picFmt(1 To MAXPIC) As Long, picData$(1 To MAXPIC), nPic As Long
Dim Shared picCImg(1 To MAXPIC) As Long, picCW(1 To MAXPIC) As Long, picCH(1 To MAXPIC) As Long
Dim Shared selPicK As Long, selPicX As Long, selPicY As Long, selPicW As Long, selPicH As Long
Dim Shared picDrag As Long, picDragK As Long, picDir As Long, picSW As Long, picSH As Long, picMX As Long, picMY As Long
Dim Shared hexTab$(0 To 255), hexVal(0 To 255) As Long
Dim Shared rpDepthNow As Long, rpPictDepth As Long, rpPicType As Long, rpHex$, rpRaw$
Dim Shared rpPicW As Long, rpPicH As Long, rpPicGW As Long, rpPicGH As Long, rpPicSX As Long, rpPicSY As Long
Dim Shared snapped As Long, preSnapW As Long, preSnapH As Long, snapZone As Long, dragMoved As Long
Dim Shared lastPX As Long, lastPY As Long
Dim Shared psPaper As Long, psLand As Long, psML As Long, psMR As Long, psMT As Long, psMB As Long

'=====================================================================
On Error GoTo ErrTrap

InitAll

Restore IconData
For ic = 1 To 19
    For ir = 1 To 16
        Read rw$
        iconRow$(ic, ir) = rw$
    Next ir
Next ic
BuildIcons

cmdF$ = LTrim$(RTrim$(Command$))
If Left$(cmdF$, 1) = Chr$(34) Then cmdF$ = Mid$(cmdF$, 2)
If Right$(cmdF$, 1) = Chr$(34) Then cmdF$ = Left$(cmdF$, Len(cmdF$) - 1)
If cmdF$ <> "" Then
    If _FileExists(cmdF$) Then LoadDocument cmdF$
End If

MainLoop
SaveSettings
System

'---------------------------------------------------------------------
ErrTrap:
If quietErr Then
    errFlag = -1
    Resume Next
End If
errHits = errHits + 1
errMsg$ = "Error" + Str$(Err) + " (" + _ErrorMessage$ + ") on line" + Str$(_ErrorLine)
WriteCrashLog errMsg$
If errHits > 8 Then
    SaveRecovery
    r = _MessageBox(APPNAME, errMsg$ + Chr$(10) + "Too many errors, so InkPad will close." + Chr$(10) + "Your document was saved as InkPad-recovered.rtf next to the program.", "ok", "error")
    System
End If
r = _MessageBox(APPNAME, errMsg$ + Chr$(10) + Chr$(10) + "OK = try to carry on.   Cancel = save a recovery copy and quit." + Chr$(10) + "(Details were added to InkPad-crash.txt.)", "okcancel", "error")
If r = 0 Then
    SaveRecovery
    System
End If
Resume Next

'---------------------------------------------------------------------
' 16x16 toolbar icons.  K black W white G grey S silver Y yellow
' O olive N navy B blue R red M maroon g green T teal  . = clear
'---------------------------------------------------------------------
IconData:
' 1 New
Data "................","...KKKKKKK......","...KWWWWWKK.....","...KWWWWWKWK....","...KWWWWWKKKK...","...KWWWWWWWWK...","...KWWWWWWWWK...","...KWWWWWWWWK..."
Data "...KWWWWWWWWK...","...KWWWWWWWWK...","...KWWWWWWWWK...","...KWWWWWWWWK...","...KWWWWWWWWK...","...KWWWWWWWWK...","...KKKKKKKKKK...","................"
' 2 Open
Data "................",".........KKK....","........K...K.K.",".............KK.",".KKK........KKK.","KYWYKKKKKKK.....","KWYWYWYWYWK.....","KYWYWYWYWYK....."
Data "KWYWYWKKKKKKKKKK","KYWYWKOOOOOOOOOK","KWYWKOOOOOOOOOK.","KYWKOOOOOOOOOK..","KWKOOOOOOOOOK...","KKOOOOOOOOOK....","KKKKKKKKKKK.....","................"
' 3 Save
Data "................",".KKKKKKKKKKKKK..",".KOKWWWWWWWKOK..",".KOKWWWWWWWKKK..",".KOKWWWWWWWKOK..",".KOKWWWWWWWKOK..",".KOOKKKKKKKOOK..",".KOOOOOOOOOOOK.."
Data ".KOOKKKKKKKKOK..",".KOOKKKKKKKKOK..",".KOOKKWWKKKKOK..",".KOOKKWWKKKKOK..",".KOOKKWWKKKKOK..","..KKKKKKKKKKKK..","................","................"
' 4 Print
Data "................","....KKKKKKKK....","....KWWWWWWK....","....KWKKKKWK....","....KWWWWWWK....","..KKKKKKKKKKKK..",".KSSSSSSSSSSSSK.",".KSSSSSSSSSYYSK."
Data ".KSSSSSSSSSSSSK.",".KGGGGGGGGGGGGK.",".KSSSSSSSSSSSSK.","..KKKKKKKKKKKK..","...KWWWWWWWWK...","...KWWWWWWWWK...","...KKKKKKKKKK...","................"
' 5 Print preview
Data "................",".KKKKKKKK.......",".KWWWWWWKK......",".KWKKKKWKWK.....",".KWWWWWWKKKK....",".KWKKKKKKWWK....",".KWWWWKKKKWK....",".KWKKKSSSSKK...."
Data ".KWWWKSWSSSK....",".KWKKKSSSSSK....",".KWWWWKSSSKKK...",".KWKKKKKKKKKKK..",".KWWWWWWWWWKKKK.",".KKKKKKKKKKK.KK.","................","................"
' 6 Find
Data "................","................","..KKK.....KKK...","..KNK.....KNK...",".KKNKK...KKNKK..",".KNNNKKKKKNNNK..",".KNSNKNKNKNSNK..","KKNSNKKKKKNSNKK."
Data "KNNNNNK.KNNNNNK.","KNSSSNK.KNSSSNK.","KNSSSNK.KNSSSNK.","KNNNNNK.KNNNNNK.","KKKKKKK.KKKKKKK.","................","................","................"
' 7 Cut
Data "................","....K.....K.....","....K.....K.....","....K.....K.....","....KK...KK.....",".....K...K......",".....KK.KK......","......KKK......."
Data ".......K........","......NKN.......","....NNN.NNN.....","...N..N.N..N....","...N..N.N..N....","...N..N.N..N....","....NN...NN.....","................"
' 8 Copy
Data "................","KKKKKK..........","KWWWWKK.........","KWKKWKWK........","KWWWWKKKK.......","KWKKKKKKKKKK....","KWWWWKWWWWKKK...","KWKKKKWKKWKWK..."
Data "KWWWWKWWWWKKKK..","KKKKKKWKKKKKWK..",".....KWWWWWWWK..",".....KWKKKKKWK..",".....KWWWWWWWK..",".....KWKKKKKWK..",".....KWWWWWWWK..",".....KKKKKKKKK.."
' 9 Paste
Data "................",".....KKKK.......",".KKKKKSSKKKKK...",".KOOKSKKSKOOK...",".KOKKKKKKKKOK...",".KOOOOOOOOOOK...",".KOOOOKKKKKKKKK.",".KOOOOKWWWWWWWK."
Data ".KOOOOKWKKKKKWK.",".KOOOOKWWWWWWWK.",".KOOOOKWKKKKKWK.",".KOOOOKWWWWWWWK.",".KOOOOKWKKKKWWK.",".KKKKKKWWWWWWWK.","......KKKKKKKKK.","................"
' 10 Undo
Data "................","................","................","....N...........","...NN...........","..NNNNNNNN......",".NNNNNNNNNN.....","..NN......NN...."
Data "...N.......N....","...........N....","...........N....","..........NN....",".........NN.....","................","................","................"
' 11 Date/Time
Data "................",".KKKKKKKKKKKK...",".KMMMMMMMMMMK...",".KMMMMMMMMMMK...",".KKKKKKKKKKKK...",".KWWWWWWWWWWK...",".KWKWKWKWKWWK...",".KWWWWWWKKKKK..."
Data ".KWKWKWKWWWWWK..",".KWWWWWKWWKWWWK.",".KWKWKWKWWKWWWK.",".KWWWWWKWWKKKWK.",".KKKKKKKWWWWWWK.","........KWWWWWK.",".........KKKKK..","................"
' 12 Bold
Data "................","................","................","...KKKKKKK......","....KKK..KK.....","....KKK..KK.....","....KKK..KK.....","....KKKKKK......"
Data "....KKK..KK.....","....KKK...KK....","....KKK...KK....","....KKK..KK.....","...KKKKKKK......","................","................","................"
' 13 Italic
Data "................","................","................",".......KKKK.....","........KK......","........KK......",".......KK.......",".......KK......."
Data "......KK........","......KK........",".....KK.........",".....KK.........","....KKKK........","................","................","................"
' 14 Underline
Data "................","................","................","...KKK...KKK....","....K.....K.....","....K.....K.....","....K.....K.....","....K.....K....."
Data "....K.....K.....","....K.....K.....",".....K...K......","......KKK.......","................","...KKKKKKKKK....","................","................"
' 15 Colour
Data "................",".....KKKKK......","...KKWWWWWKK....","..KWWRRWWBBWK...",".KWWWRRWWBBWWK..",".KWYYWWWWWWWWK..","KWWYYWWWKKWWWWK.","KWWWWWWKWWKWWWK."
Data "KWgWWWWKWWKWWK..","KWggWWWWKKWWK...",".KWWWWWWWWWK....","..KKKWWWWWK.....",".....KKKKK......","................","................","................"
' 16 Align left
Data "................","................","..KKKKKKKKKKKK..","................","..KKKKKKKK......","................","..KKKKKKKKKKKK..","................"
Data "..KKKKKKKK......","................","..KKKKKKKKKKKK..","................","..KKKKKKKK......","................","................","................"
' 17 Center
Data "................","................","..KKKKKKKKKKKK..","................","....KKKKKKKK....","................","..KKKKKKKKKKKK..","................"
Data "....KKKKKKKK....","................","..KKKKKKKKKKKK..","................","....KKKKKKKK....","................","................","................"
' 18 Align right
Data "................","................","..KKKKKKKKKKKK..","................","......KKKKKKKK..","................","..KKKKKKKKKKKK..","................"
Data "......KKKKKKKK..","................","..KKKKKKKKKKKK..","................","......KKKKKKKK..","................","................","................"
' 19 Bullets
Data "................","................","..KK..KKKKKKKK..","..KK............","................","..KK..KKKKKKKK..","..KK............","................"
Data "..KK..KKKKKKKK..","..KK............","................","..KK..KKKKKKKK..","..KK............","................","................","................"

'=====================================================================
'  START-UP
'=====================================================================
Sub InitAll
    cFace = _RGB32(212, 208, 200)
    cShadow = _RGB32(128, 128, 128)
    cDark = _RGB32(64, 64, 64)
    cWhite = _RGB32(255, 255, 255)
    cBlack = _RGB32(0, 0, 0)
    cHi = _RGB32(10, 36, 106)
    cTip = _RGB32(255, 255, 225)
    If InStr(_OS$, "[WINDOWS]") > 0 Then pathSep$ = "\" Else pathSep$ = "/"
    iniPath$ = _StartDir$ + pathSep$ + "InkPad.ini"
    showTB = -1: showFB = -1: showRuler = -1: showSB = -1
    wrapMode = 2: unitMode = 0
    gScale = 1: printMode = 0
    curTb = -1
    InitPapers
    pgPaper = 1: pgLand = 0: pgML = 1800: pgMR = 1800: pgMT = 1440: pgMB = 1440
    winW = 820: winH = 640
    isWin = (pathSep$ = "\")
    wantFrame = isWin
    LoadSettings
    openMaxPending = openMax
    If isWin = 0 Then wantFrame = 0
    If winW > _DesktopWidth - 20 Then winW = _DesktopWidth - 20
    If winH > _DesktopHeight - 60 Then winH = _DesktopHeight - 60
    If winW < 400 Then winW = 400
    If winH < 300 Then winH = 300
    useFrame = 0: fw = 0: capH = 0
    uiFH = 16
    SetWinSize winW, winH
    measImg = _NewImage(32, 32, 32)
    InitCodepage
    fontDir$ = Environ$("WINDIR")
    If fontDir$ = "" Then fontDir$ = "C:\Windows"
    fontDir$ = fontDir$ + pathSep$ + "Fonts" + pathSep$
    If pathSep$ = "/" Then fontDir$ = "/usr/share/fonts/truetype/msttcorefonts/"
    InitFaces
    uiFont = TryFont("tahoma.ttf", 13)
    If uiFont <= 0 Then uiFont = TryFont("micross.ttf", 13)
    If uiFont <= 0 Then uiFont = TryFont("arial.ttf", 13)
    If uiFont <= 0 Then uiFont = 16
    uiBold = TryFont("tahomabd.ttf", 13)
    If uiBold <= 0 Then uiBold = uiFont
    uiFH = _FontHeight(uiFont)
    UseFont uiFont
    RecalcPage
    InitPalette
    For i = 0 To 255
        hexTab$(i) = LCase$(Right$("0" + Hex$(i), 2))
        hexVal(i) = 0
    Next
    For i = 0 To 9: hexVal(48 + i) = i: Next
    For i = 0 To 5: hexVal(65 + i) = 10 + i: hexVal(97 + i) = 10 + i: Next
    selPicK = -1
    InitMenus
    MakeDither
    NewDocument
    _AcceptFileDrop On
    SetWinSize winW, winH
    _ScreenMove _Middle
End Sub

Function TryFont (f$, sz)
    TryFont = -1
    If _FileExists(fontDir$ + f$) Then TryFont = _LoadFont(fontDir$ + f$, sz)
End Function

Sub UseFont (h)
    _Font h, scrImg
    _PrintMode _KeepBackground , scrImg
End Sub

Sub InitCodepage
    ' Windows-1252 characters 128-159 -> Unicode, so accented text shows right
    t$ = "8364,129,8218,402,8222,8230,8224,8225,710,8240,352,8249,338,141,381,143,144,8216,8217,8220,8221,8226,8211,8212,732,8482,353,8250,339,157,382,376,"
    p = 1
    For i = 128 To 159
        q = InStr(p, t$, ",")
        v = Val(Mid$(t$, p, q - p))
        cpU(i) = v
        _MapUnicode v To i
        p = q + 1
    Next
    For i = 160 To 255
        _MapUnicode i To i
    Next
End Sub

Sub AddFace (nm$, f0$, f1$, f2$, f3$)
    If nFace >= MAXFACE Then Exit Sub
    If _FileExists(fontDir$ + f0$) = 0 Then Exit Sub
    nFace = nFace + 1
    faceName$(nFace) = nm$
    faceFile$(nFace, 0) = fontDir$ + f0$
    faceFile$(nFace, 1) = "": faceFile$(nFace, 2) = "": faceFile$(nFace, 3) = ""
    If f1$ <> "" Then
        If _FileExists(fontDir$ + f1$) Then faceFile$(nFace, 1) = fontDir$ + f1$
    End If
    If f2$ <> "" Then
        If _FileExists(fontDir$ + f2$) Then faceFile$(nFace, 2) = fontDir$ + f2$
    End If
    If f3$ <> "" Then
        If _FileExists(fontDir$ + f3$) Then faceFile$(nFace, 3) = fontDir$ + f3$
    End If
End Sub

Sub InitFaces
    nFace = 0
    If isWin Then
        ' every installed font, by its real name
        ScanFontDir fontDir$
        e$ = Environ$("LOCALAPPDATA")
        If e$ <> "" Then ScanFontDir e$ + "\Microsoft\Windows\Fonts\"
        FixFamilies
    End If
    If nFace = 0 Then InitFixedFaces
    If nFace = 0 Then
        nFace = 1
        faceName$(1) = "System"
        For i = 0 To 3: faceFile$(1, i) = "": Next
    End If
    defFace = FindFace("Arial")
    If defFace = 0 Then defFace = 1
    courFace = FindFace("Courier New")
    If courFace = 0 Then courFace = defFace
End Sub

' The fonts InkPad looked for before it could read font names
Sub InitFixedFaces
    AddFace "Arial", "arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf"
    AddFace "Arial Black", "ariblk.ttf", "", "", ""
    AddFace "Book Antiqua", "bkant.ttf", "antquab.ttf", "antquai.ttf", "antquabi.ttf"
    AddFace "Bookman Old Style", "bookos.ttf", "bookosb.ttf", "bookosi.ttf", "bookosbi.ttf"
    AddFace "Calibri", "calibri.ttf", "calibrib.ttf", "calibrii.ttf", "calibriz.ttf"
    AddFace "Century Gothic", "gothic.ttf", "gothicb.ttf", "gothici.ttf", "gothicbi.ttf"
    AddFace "Comic Sans MS", "comic.ttf", "comicbd.ttf", "comici.ttf", "comicz.ttf"
    AddFace "Courier New", "cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf"
    AddFace "Garamond", "gara.ttf", "garabd.ttf", "garait.ttf", ""
    AddFace "Georgia", "georgia.ttf", "georgiab.ttf", "georgiai.ttf", "georgiaz.ttf"
    AddFace "Impact", "impact.ttf", "", "", ""
    AddFace "Lucida Console", "lucon.ttf", "", "", ""
    AddFace "Palatino Linotype", "pala.ttf", "palab.ttf", "palai.ttf", "palabi.ttf"
    AddFace "Segoe UI", "segoeui.ttf", "segoeuib.ttf", "segoeuii.ttf", "segoeuiz.ttf"
    AddFace "Tahoma", "tahoma.ttf", "tahomabd.ttf", "", ""
    AddFace "Times New Roman", "times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf"
    AddFace "Trebuchet MS", "trebuc.ttf", "trebucbd.ttf", "trebucit.ttf", "trebucbi.ttf"
    AddFace "Verdana", "verdana.ttf", "verdanab.ttf", "verdanai.ttf", "verdanaz.ttf"
End Sub

'=====================================================================
'  INSTALLED FONTS
'  Every TrueType/OpenType font in the Windows Fonts folder (and the
'  user's own fonts folder) is listed by its real family name, read
'  from inside the font file. Bold, Italic and Bold Italic are matched
'  to the right files of each family.
'=====================================================================
Function BE16 (s$, p)
    BE16 = Asc(s$, p) * 256 + Asc(s$, p + 1)
End Function

Function BE32# (s$, p)
    BE32# = ((Asc(s$, p) * 256# + Asc(s$, p + 1)) * 256# + Asc(s$, p + 2)) * 256# + Asc(s$, p + 3)
End Function

Function ReadAt$ (ff, at#, n)
    s$ = Space$(n)
    Get #ff, at# + 1, s$
    ReadAt$ = s$
End Function

Function NameStr$ (ff, r$, p, sBase#, flen#)
    NameStr$ = ""
    plat = BE16(r$, p): ln = BE16(r$, p + 8): sofs = BE16(r$, p + 10)
    If ln < 1 Or ln > 512 Or sBase# + sofs + ln > flen# Then Exit Function
    s$ = ReadAt$(ff, sBase# + sofs, ln)
    If plat = 3 Then
        o$ = ""
        For i = 1 To ln - 1 Step 2
            c = Asc(s$, i) * 256 + Asc(s$, i + 1)
            If c >= 32 And c < 256 Then o$ = o$ + Chr$(c)
        Next
        NameStr$ = o$
    Else
        NameStr$ = s$
    End If
End Function

' Reads the family and style names from a font file
Function FontNames (path$, fam$, sty$)
    FontNames = 0: fam$ = "": sty$ = ""
    quietErr = -1: errFlag = 0
    ff = FreeFile
    Open path$ For Binary Access Read As #ff
    If errFlag Then quietErr = 0: Exit Function
    flen# = LOF(ff)
    If flen# >= 64 Then
        fbase# = 0
        h$ = ReadAt$(ff, 0, 12)
        If Left$(h$, 4) = "ttcf" Then
            ' a font collection: use the first font in it
            o$ = ReadAt$(ff, 12, 4)
            fbase# = BE32#(o$, 1)
            h$ = ReadAt$(ff, fbase#, 12)
        End If
        nt = BE16(h$, 5)
        nameOfs# = -1
        If nt >= 1 And nt <= 200 And fbase# + 12 + nt * 16 <= flen# Then
            t$ = ReadAt$(ff, fbase# + 12, nt * 16)
            For i = 0 To nt - 1
                If Mid$(t$, i * 16 + 1, 4) = "name" Then nameOfs# = BE32#(t$, i * 16 + 9): Exit For
            Next
        End If
        If nameOfs# >= 0 And nameOfs# + 6 <= flen# Then
            nh$ = ReadAt$(ff, nameOfs#, 6)
            cnt = BE16(nh$, 3): sofs = BE16(nh$, 5)
            If cnt > 0 And cnt < 2000 And nameOfs# + 6 + cnt * 12 <= flen# Then
                r$ = ReadAt$(ff, nameOfs# + 6, cnt * 12)
                best1 = 0: best2 = 0: sc1 = 0: sc2 = 0
                For i = 0 To cnt - 1
                    p = i * 12 + 1
                    plat = BE16(r$, p): enc = BE16(r$, p + 2): lang = BE16(r$, p + 4): nid = BE16(r$, p + 6)
                    If nid = 1 Or nid = 2 Then
                        sc = 0
                        If plat = 3 Then
                            sc = 2
                            If lang = &H409 Then sc = 3
                        ElseIf plat = 1 And enc = 0 Then
                            sc = 1
                        End If
                        If nid = 1 And sc > sc1 Then sc1 = sc: best1 = p
                        If nid = 2 And sc > sc2 Then sc2 = sc: best2 = p
                    End If
                Next
                If best1 Then fam$ = _Trim$(NameStr$(ff, r$, best1, nameOfs# + sofs, flen#))
                If best2 Then sty$ = _Trim$(NameStr$(ff, r$, best2, nameOfs# + sofs, flen#))
            End If
        End If
    End If
    Close #ff
    FontNames = (Len(fam$) > 0 And errFlag = 0)
    quietErr = 0
End Function

' Files one font under its family; slot 0 regular, 1 bold, 2 italic, 3 both
Sub AddFontFile (fam$, sty$, path$)
    If Left$(fam$, 1) = "@" Then Exit Sub
    s$ = LCase$(sty$)
    slot = 0
    If InStr(s$, "bold") Then slot = 1
    If InStr(s$, "italic") > 0 Or InStr(s$, "oblique") > 0 Then slot = slot + 2
    fi = FindFace(fam$)
    If fi = 0 Then
        If nFace >= MAXFACE Then Exit Sub
        nFace = nFace + 1: fi = nFace
        faceName$(fi) = fam$
        For j = 0 To 3: faceFile$(fi, j) = "": Next
    End If
    If faceFile$(fi, slot) = "" Then
        faceFile$(fi, slot) = path$
    ElseIf slot = 0 And (s$ = "regular" Or s$ = "normal" Or s$ = "roman") Then
        faceFile$(fi, slot) = path$
    End If
End Sub

Sub ScanFontDir (d$)
    If Len(d$) < 4 Then Exit Sub
    If _DirExists(d$) = 0 Then Exit Sub
    ReDim fl$(1 To 4000)
    n = 0
    e$ = _Files$(d$ + "*.*")
    Do While Len(e$) > 0 And n < 4000
        x$ = LCase$(Right$(e$, 4))
        If x$ = ".ttf" Or x$ = ".otf" Or x$ = ".ttc" Then
            n = n + 1
            If InStr(e$, "\") > 0 Or InStr(e$, "/") > 0 Then fl$(n) = e$ Else fl$(n) = d$ + e$
        End If
        e$ = _Files$
    Loop
    For i = 1 To n
        If FontNames(fl$(i), fam$, sty$) Then AddFontFile fam$, sty$, fl$(i)
    Next
End Sub

' A family needs a file to load; one with only, say, a bold file uses that
Sub FixFamilies
    j = 0
    For i = 1 To nFace
        ok = 0
        For s = 0 To 3
            If faceFile$(i, s) <> "" Then ok = -1
        Next
        If ok Then
            j = j + 1
            faceName$(j) = faceName$(i)
            For s = 0 To 3: faceFile$(j, s) = faceFile$(i, s): Next
        End If
    Next
    nFace = j
    ' alphabetical, as in WordPad's font list
    For i = 2 To nFace
        j = i
        Do While j > 1
            If UCase$(faceName$(j - 1)) <= UCase$(faceName$(j)) Then Exit Do
            Swap faceName$(j - 1), faceName$(j)
            For s = 0 To 3: Swap faceFile$(j - 1, s), faceFile$(j, s): Next
            j = j - 1
        Loop
    Next
End Sub

Function FindFace (nm$)
    FindFace = 0
    u$ = UCase$(LTrim$(RTrim$(nm$)))
    For i = 1 To nFace
        If UCase$(faceName$(i)) = u$ Then FindFace = i: Exit Function
    Next
End Function

Function MatchFace (nm$)
    f = FindFace(nm$)
    If f = 0 Then
        u$ = UCase$(nm$)
        If InStr(u$, "COURIER") > 0 Or InStr(u$, "MONO") > 0 Or InStr(u$, "CONSOL") > 0 Then f = courFace
        If f = 0 Then
            If InStr(u$, "TIMES") > 0 Or InStr(u$, "ROMAN") > 0 Or InStr(u$, "CAMBRIA") > 0 Then f = FindFace("Times New Roman")
        End If
        If f = 0 Then f = defFace
    End If
    MatchFace = f
End Function

Sub InitPalette
    n$ = "Black,Maroon,Green,Olive,Navy,Purple,Teal,Gray,Silver,Red,Lime,Yellow,Blue,Fuchsia,Aqua,White"
    v$ = "0,0,0,128,0,0,0,128,0,128,128,0,0,0,128,128,0,128,0,128,128,128,128,128,192,192,192,255,0,0,0,255,0,255,255,0,0,0,255,255,0,255,0,255,255,255,255,255"
    For i = 0 To 15
        palName$(i) = Piece$(n$, i)
        palRGB(i) = RgbV(Val(Piece$(v$, i * 3)), Val(Piece$(v$, i * 3 + 1)), Val(Piece$(v$, i * 3 + 2)))
    Next
End Sub

Sub InitMenus
    nMenu = 0: nMi = 0
    AddMenu "&File"
    AddItem 1, "&New", "Ctrl+N", 101, "Creates a new document."
    AddItem 1, "&Open...", "Ctrl+O", 102, "Opens an existing document."
    AddItem 1, "&Save", "Ctrl+S", 103, "Saves the active document."
    AddItem 1, "Save &As...", "", 104, "Saves the active document with a new name."
    AddItem 1, "-", "", 0, ""
    AddItem 1, "&Print...", "Ctrl+P", 105, "Prints the active document."
    AddItem 1, "Print Pre&view", "", 106, "Displays full pages."
    AddItem 1, "Page Set&up...", "", 107, "Changes the page layout settings."
    AddItem 1, "-", "", 110, ""
    AddItem 1, "1", "", 111, "Opens this document."
    AddItem 1, "2", "", 112, "Opens this document."
    AddItem 1, "3", "", 113, "Opens this document."
    AddItem 1, "4", "", 114, "Opens this document."
    AddItem 1, "-", "", 0, ""
    AddItem 1, "Sen&d...", "", 108, "Sends a copy of the document through electronic mail."
    AddItem 1, "-", "", 0, ""
    AddItem 1, "E&xit", "", 109, "Quits InkPad; prompts to save documents."
    AddMenu "&Edit"
    AddItem 2, "&Undo", "Ctrl+Z", 201, "Undoes the last action."
    AddItem 2, "-", "", 0, ""
    AddItem 2, "Cu&t", "Ctrl+X", 202, "Cuts the selection and puts it on the Clipboard."
    AddItem 2, "&Copy", "Ctrl+C", 203, "Copies the selection and puts it on the Clipboard."
    AddItem 2, "&Paste", "Ctrl+V", 204, "Inserts Clipboard contents."
    AddItem 2, "Paste &Special...", "", 205, "Inserts Clipboard contents with options."
    AddItem 2, "Cle&ar", "Del", 206, "Erases the selection."
    AddItem 2, "Select A&ll", "Ctrl+A", 207, "Selects the entire document."
    AddItem 2, "-", "", 0, ""
    AddItem 2, "&Find...", "Ctrl+F", 208, "Finds the specified text."
    AddItem 2, "Find &Next", "F3", 209, "Repeats the last find."
    AddItem 2, "R&eplace...", "Ctrl+H", 210, "Replaces specific text with different text."
    AddItem 2, "-", "", 0, ""
    AddItem 2, "Lin&ks...", "", 211, "Edits the links."
    AddItem 2, "Object P&roperties", "Alt+Enter", 212, "Edits the properties of the selected object."
    AddItem 2, "&Object", "", 213, "Edits the selected object."
    AddMenu "&View"
    AddItem 3, "&Toolbar", "", 301, "Shows or hides the toolbar."
    AddItem 3, "&Format Bar", "", 302, "Shows or hides the format bar."
    AddItem 3, "&Ruler", "", 303, "Shows or hides the ruler."
    AddItem 3, "&Status Bar", "", 304, "Shows or hides the status bar."
    AddItem 3, "-", "", 0, ""
    AddItem 3, "&Options...", "", 305, "Changes the options for the document."
    AddMenu "&Insert"
    AddItem 4, "&Date and Time...", "", 401, "Inserts the current date and/or time."
    AddItem 4, "&Picture...", "", 403, "Inserts a picture from a file."
    AddItem 4, "&Object...", "", 402, "Inserts a new embedded object."
    AddMenu "F&ormat"
    AddItem 5, "&Font...", "", 501, "Changes the font of the selection."
    AddItem 5, "&Bullet Style", "", 502, "Inserts a bullet on this line."
    AddItem 5, "&Paragraph...", "", 503, "Changes the paragraph indents and alignment."
    AddItem 5, "&Tabs...", "", 504, "Changes the tabs for the selected paragraph."
    AddMenu "&Help"
    AddItem 6, "&Help Topics", "", 601, "Lists Help topics."
    AddItem 6, "-", "", 0, ""
    AddItem 6, "&About InkPad", "", 602, "Displays program information and version number."
    ' right-click menu
    AddItem 8, "&Restore", "", 701, "Restores the window to normal size."
    AddItem 8, "&Move", "", 702, "Changes the window position."
    AddItem 8, "&Size", "", 703, "Changes the window size."
    AddItem 8, "Mi&nimize", "", 704, "Reduces the window to a button."
    AddItem 8, "Ma&ximize", "", 705, "Enlarges the window to full size."
    AddItem 8, "-", "", 0, ""
    AddItem 8, "&Close", "Alt+F4", 706, "Closes the window."
    AddItem 9, "Cu&t", "", 202, "Cuts the selection and puts it on the Clipboard."
    AddItem 9, "&Copy", "", 203, "Copies the selection and puts it on the Clipboard."
    AddItem 9, "&Paste", "", 204, "Inserts Clipboard contents."
    AddItem 9, "-", "", 0, ""
    AddItem 9, "&Font...", "", 501, "Changes the font of the selection."
    AddItem 9, "&Bullet Style", "", 502, "Inserts a bullet on this line."
    AddItem 9, "P&aragraph...", "", 503, "Changes the paragraph indents and alignment."
    AddItem 9, "-", "", 0, ""
    AddItem 9, "Picture P&roperties...", "", 212, "Changes the size of the selected picture."
    x = 2
    For m = 1 To nMenu
        menuX(m) = x
        menuW(m) = TextW(StripAmp$(mTitle$(m))) + 14
        x = x + menuW(m)
    Next
End Sub

Sub AddMenu (t$)
    nMenu = nMenu + 1
    mTitle$(nMenu) = t$
End Sub

Sub AddItem (m, lab$, k$, id, hlp$)
    nMi = nMi + 1
    miMenu(nMi) = m: miLabel$(nMi) = lab$: miKey$(nMi) = k$
    miId(nMi) = id: miHelp$(nMi) = hlp$
End Sub

Sub MakeDither
    dithV = _NewImage(16, 2400, 32)
    _Dest dithV
    For yy = 0 To 2399
        For xx = 0 To 15
            If ((xx + yy) And 1) = 0 Then PSet (xx, yy), cWhite Else PSet (xx, yy), cFace
        Next
    Next
    dithH = _NewImage(3000, 16, 32)
    _Dest dithH
    For yy = 0 To 15
        For xx = 0 To 2999
            If ((xx + yy) And 1) = 0 Then PSet (xx, yy), cWhite Else PSet (xx, yy), cFace
        Next
    Next
    dithB = _NewImage(32, 32, 32)
    _Dest dithB
    For yy = 0 To 31
        For xx = 0 To 31
            If ((xx + yy) And 1) = 0 Then PSet (xx, yy), cWhite Else PSet (xx, yy), cFace
        Next
    Next
    _Dest scrImg
End Sub

Sub ClearAlpha (img)
    _DontBlend img
    _Dest img
    Line (0, 0)-(_Width(img) - 1, _Height(img) - 1), _RGBA32(0, 0, 0, 0), BF
    _Blend img
End Sub

Sub PalSet (ch$, pc As _Unsigned Long)
    Select Case ch$
        Case "K": pc = _RGB32(0, 0, 0)
        Case "W": pc = _RGB32(255, 255, 255)
        Case "G": pc = _RGB32(128, 128, 128)
        Case "S": pc = _RGB32(192, 192, 192)
        Case "Y": pc = _RGB32(255, 255, 0)
        Case "O": pc = _RGB32(128, 128, 0)
        Case "N": pc = _RGB32(0, 0, 128)
        Case "B": pc = _RGB32(0, 0, 255)
        Case "R": pc = _RGB32(255, 0, 0)
        Case "M": pc = _RGB32(128, 0, 0)
        Case "g": pc = _RGB32(0, 128, 0)
        Case "T": pc = _RGB32(0, 128, 128)
        Case Else: pc = _RGB32(255, 0, 255)
    End Select
End Sub

Sub BuildIcons
    Dim pc As _Unsigned Long
    For ic = 1 To 19
        iconImg(ic) = _NewImage(16, 16, 32)
        iconDis(ic) = _NewImage(17, 17, 32)
        ClearAlpha iconImg(ic)
        ClearAlpha iconDis(ic)
        For pass = 1 To 2
            For r = 1 To 16
                rw$ = iconRow$(ic, r)
                For c = 1 To 16
                    ch$ = Mid$(rw$, c, 1)
                    If ch$ <> "." And ch$ <> "" Then
                        dark = (InStr("WYS", ch$) = 0)
                        If pass = 1 Then
                            PalSet ch$, pc
                            _Dest iconImg(ic)
                            PSet (c - 1, r - 1), pc
                            If dark Then
                                _Dest iconDis(ic)
                                PSet (c, r), cWhite
                            End If
                        Else
                            If dark Then
                                _Dest iconDis(ic)
                                PSet (c - 1, r - 1), cShadow
                            End If
                        End If
                    End If
                Next
            Next
        Next
    Next
    _Dest scrImg
End Sub

'=====================================================================
'  SETTINGS
'=====================================================================
Sub LoadSettings
    If _FileExists(iniPath$) = 0 Then Exit Sub
    ff = FreeFile
    Open iniPath$ For Input As #ff
    Do While Not EOF(ff)
        Line Input #ff, l$
        p = InStr(l$, "=")
        If p > 0 Then
            k$ = LCase$(Left$(l$, p - 1)): v$ = Mid$(l$, p + 1)
            Select Case k$
                Case "toolbar": showTB = (Val(v$) <> 0)
                Case "formatbar": showFB = (Val(v$) <> 0)
                Case "ruler": showRuler = (Val(v$) <> 0)
                Case "statusbar": showSB = (Val(v$) <> 0)
                Case "wrap": wrapMode = Val(v$)
                Case "units": unitMode = Val(v$)
                Case "width": winW = Val(v$)
                Case "height": winH = Val(v$)
                Case "maximized": startMax = (Val(v$) <> 0)
                Case "titlebar": wantFrame = (Val(v$) <> 0)
                Case "openmaximised": openMax = (Val(v$) <> 0)
                Case "recent1": recent$(1) = v$
                Case "recent2": recent$(2) = v$
                Case "recent3": recent$(3) = v$
                Case "recent4": recent$(4) = v$
                Case "paper": pgPaper = Val(v$)
                Case "landscape": pgLand = (Val(v$) <> 0)
                Case "marginleft": pgML = Val(v$)
                Case "marginright": pgMR = Val(v$)
                Case "margintop": pgMT = Val(v$)
                Case "marginbottom": pgMB = Val(v$)
            End Select
        End If
    Loop
    Close #ff
    If wrapMode < 0 Or wrapMode > 2 Then wrapMode = 2
    If unitMode < 0 Or unitMode > 1 Then unitMode = 0
    If pgPaper < 1 Or pgPaper > 6 Then pgPaper = 1
End Sub

Sub SaveSettings
    ff = FreeFile
    Open iniPath$ For Output As #ff
    Print #ff, "toolbar=" + NumS$(Abs(showTB))
    Print #ff, "formatbar=" + NumS$(Abs(showFB))
    Print #ff, "ruler=" + NumS$(Abs(showRuler))
    Print #ff, "statusbar=" + NumS$(Abs(showSB))
    Print #ff, "wrap=" + NumS$(wrapMode)
    Print #ff, "units=" + NumS$(unitMode)
    If isMax Then
        Print #ff, "width=" + NumS$(normW)
        Print #ff, "height=" + NumS$(normH)
    Else
        Print #ff, "width=" + NumS$(winW)
        Print #ff, "height=" + NumS$(winH)
    End If
    Print #ff, "maximized=" + NumS$(Abs(isMax))
    Print #ff, "titlebar=" + NumS$(Abs(wantFrame))
    Print #ff, "openmaximised=" + NumS$(Abs(openMax))
    For i = 1 To 4
        Print #ff, "recent" + NumS$(i) + "=" + recent$(i)
    Next
    Print #ff, "paper=" + NumS$(pgPaper)
    Print #ff, "landscape=" + NumS$(Abs(pgLand))
    Print #ff, "marginleft=" + NumS$(pgML)
    Print #ff, "marginright=" + NumS$(pgMR)
    Print #ff, "margintop=" + NumS$(pgMT)
    Print #ff, "marginbottom=" + NumS$(pgMB)
    Close #ff
End Sub

Sub AddRecent (f$)
    Dim tmp$(1 To 4)
    tmp$(1) = f$: n = 1
    For i = 1 To 4
        If recent$(i) <> "" And UCase$(recent$(i)) <> UCase$(f$) And n < 4 Then
            n = n + 1: tmp$(n) = recent$(i)
        End If
    Next
    For i = 1 To 4: recent$(i) = tmp$(i): Next
    SaveSettings
End Sub

'=====================================================================
'  MAIN LOOP
'=====================================================================
Sub MainLoop
    blinkT = Timer(.001)
    Do
        _Limit 60
        If _Resize Then HandleResize
        ex = _Exit
        If ex <> 0 Or exitPending <> 0 Then
            exitPending = 0
            If ConfirmDiscard Then Exit Do
        End If
        If _TotalDroppedFiles > 0 Then
            df$ = _DroppedFile$
            _FinishDrop
            If df$ <> "" Then
                If ConfirmDiscard Then LoadDocument df$
            End If
        End If
        tn# = Timer(.001)
        If tn# - clipT > 0.7 Or tn# < clipT Then
            clipT = tn#
            clipHas = (Len(ClipText$) > 0) Or (ClipHasImage <> 0)
        End If
        PollMouse
        FrameUpkeep
        If FrameMouse = 0 Then HandleMouse
        HandleKeys
        If quitApp Then Exit Do
        If needLayout Then
            DoLayout
            ow = viewW
            ComputeUI
            If wrapMode = 1 And viewW <> ow Then DoLayout
            needLayout = 0
            ClampScroll
        End If
        If wantCaret Then
            UpdateCaretPos
            EnsureCaretVisible
            wantCaret = 0
        End If
        If needRender Then RenderDoc: needRender = 0
        DrawAll
        Present
    Loop
End Sub

Sub HandleResize
    nw = _ResizeWidth: nh = _ResizeHeight
    If nw < 320 Then nw = 320
    If nh < 240 Then nh = 240
    If nw = winW And nh = winH Then Exit Sub
    SetWinSize nw, nh
End Sub

' Makes the window (and the client image inside the frame) w x h
Sub SetWinSize (w0, h0)
    w = w0: h = h0
    If w < 320 Then w = 320
    If h < 240 Then h = 240
    If w <> winW Or h <> winH Or winImg = 0 Then
        old = winImg
        winImg = _NewImage(w, h, 32)
        Screen winImg
        If old <> 0 Then _FreeImage old
        winW = w: winH = h
    End If
    CalcFrame
    cw = winW - 2 * fw: chh = winH - cliY - fw
    If cw < 100 Then cw = 100
    If chh < 100 Then chh = 100
    If scrImg = 0 Or cw <> scrW Or chh <> scrH Then
        oldc = scrImg
        scrImg = _NewImage(cw, chh, 32)
        If oldc <> 0 Then _FreeImage oldc
        scrW = cw: scrH = chh
        If uiFont <> 0 Then UseFont uiFont
    End If
    _Dest scrImg
    If uiFont <> 0 Then
        ComputeUI
        If wrapMode = 1 Then needLayout = -1
    End If
    needRender = -1
End Sub

Sub CalcFrame
    If useFrame Then
        If isMax Then fw = 0 Else fw = 4
        capH = 18
        cliX = fw: cliY = fw + capH + 1
    Else
        fw = 0: capH = 0: cliX = 0: cliY = 0
    End If
End Sub

' Composites the frame and the client image, then shows the frame
Sub Present
    If useFrame Then DrawFrame
    _PutImage (cliX, cliY), scrImg, winImg
    _Display
    _Dest scrImg
End Sub

' Redraw the main window (used behind modal dialogs)
Sub RefreshMain
    If needLayout Then
        DoLayout
        needLayout = 0
        ComputeUI
    End If
    If wantCaret Then
        UpdateCaretPos
        EnsureCaretVisible
        wantCaret = 0
    End If
    If needRender Then RenderDoc: needRender = 0
    DrawAll
    If dlgBg <> 0 Then _FreeImage dlgBg
    dlgBg = _CopyImage(scrImg)
End Sub

Sub PollMouse
    mWheel = 0
    Do While _MouseInput
        mWheel = mWheel + _MouseWheel
    Loop
    rmx = _MouseX: rmy = _MouseY
    mx = rmx - cliX: my = rmy - cliY
    mbOld1 = mb1: mbOld2 = mb2
    mb1 = _MouseButton(1): mb2 = _MouseButton(2)
    mPress = (mb1 <> 0 And mbOld1 = 0)
    mRel = (mb1 = 0 And mbOld1 <> 0)
    mPress2 = (mb2 <> 0 And mbOld2 = 0)
End Sub

'=====================================================================
'  MOUSE
'=====================================================================
Sub HandleMouse
    shift = _KeyDown(100303) Or _KeyDown(100304)
    inView = (mx >= viewL And mx < viewL + viewW And my >= viewT And my < viewT + viewH)
    wantC = 0
    If inView Or dragSel Then wantC = 1
    hd = 0
    If picDrag Then hd = picDir Else hd = PicHandleAt(mx, my)
    If hd > 0 Then wantC = DirCursor(hd)
    SetCursor wantC

    hb = 0
    For b = 1 To nBtn
        If mx >= bX(b) And mx < bX(b) + bW(b) And my >= bY(b) And my < bY(b) + bH(b) Then hb = b
    Next
    If hb <> hoverBtn Then
        hoverBtn = hb
        hoverT = Timer(.001)
    End If
    If hb > 0 Then statusMsg$ = BtnHelp$(bId(hb)) Else statusMsg$ = ""

    If mWheel <> 0 And dragSel = 0 Then
        scrollY = scrollY + mWheel * 48
        ClampScroll
        needRender = -1
    End If

    If dragSel Then
        If mb1 Then
            p = HitTest(mx - viewL - PADL + scrollX, my - viewT + scrollY)
            If p <> caret Or hitEOL <> caretEOL Then
                caret = p: caretEOL = hitEOL
                CaretMoved
            End If
        Else
            dragSel = 0
        End If
        Exit Sub
    End If
    If picDrag Then
        If mb1 Then
            PicDragMove
        Else
            picDrag = 0: statusMsg$ = ""
            needLayout = -1: wantCaret = -1
        End If
        Exit Sub
    End If
    If rulerDrag Then
        If mb1 Then
            RulerDragMove
        Else
            rulerDrag = 0
            wantCaret = -1
        End If
        Exit Sub
    End If
    If sbDrag Then
        If mb1 Then ScrollDragMove Else sbDrag = 0
        Exit Sub
    End If
    If pressBtn Then
        If mb1 = 0 Then
            b = pressBtn: pressBtn = 0
            If hb = b Then
                If BtnEnabled(bId(b)) Then DoCommand bId(b)
            End If
        End If
        Exit Sub
    End If

    If mPress Then
        If my < menuH Then
            m = MenuAt(mx)
            If m > 0 Then OpenMenu m, 0
            Exit Sub
        End If
        If hb > 0 Then
            If BtnEnabled(bId(hb)) Then
                pressBtn = hb
                hoverT = Timer(.001) + 1000
            End If
            Exit Sub
        End If
        If showFB And my >= cbY And my < cbY + 21 Then
            If mx >= cbFontX And mx < cbFontX + cbFontW Then DropFontCombo: Exit Sub
            If mx >= cbSizeX And mx < cbSizeX + cbSizeW Then DropSizeCombo: Exit Sub
            If mx >= cbScrX And mx < cbScrX + cbScrW Then DropScript: Exit Sub
        End If
        If showRuler And my >= rulY And my < rulY + rulH Then RulerPress: Exit Sub
        If mx >= viewL + viewW And mx < viewL + viewW + 16 And my >= viewT And my < viewT + viewH Then ScrollPress 1: Exit Sub
        If hasH Then
            If mx >= viewL And mx < viewL + viewW And my >= viewT + viewH And my < viewT + viewH + 16 Then ScrollPress 2: Exit Sub
        End If
        If inView Then DocPress shift: Exit Sub
    End If

    If mPress2 And inView Then
        If needLayout Then DoLayout: needLayout = 0
        p = HitTest(mx - viewL - PADL + scrollX, my - viewT + scrollY)
        a = MinL(caret, anchor): b2 = MaxL(caret, anchor)
        If a = b2 Or p < a Or p > b2 Then
            anchor = p: caret = p: caretEOL = hitEOL
            CaretMoved
        End If
        If needRender Then RenderDoc: needRender = 0
        DrawAll
        ctxX = mx: ctxY = my
        OpenMenu 9, 0
    End If
End Sub

Sub DocPress (shift)
    If needLayout Then DoLayout: needLayout = 0
    hd = PicHandleAt(mx, my)
    If hd > 0 And selPicK >= 0 Then
        k = selPicK
        picDragK = k: picDir = hd
        picSW = Doc(k).li \ 15: picSH = Doc(k).ri \ 15
        If picSW < 1 Then picSW = 1
        If picSH < 1 Then picSH = 1
        picMX = mx: picMY = my
        BeginEdit 0
        picDrag = -1
        Exit Sub
    End If
    pk = PicAt(mx - viewL - PADL + scrollX, my - viewT + scrollY)
    If pk >= 0 And shift = 0 Then
        t# = Timer(.001)
        dbl = (t# - lastClickT < 0.45 And Abs(mx - lastClickX) < 5 And Abs(my - lastClickY) < 5)
        lastClickT = t#: lastClickX = mx: lastClickY = my: clickCount = 1
        anchor = pk: caret = pk + 1: caretEOL = 0: stickyX = -1
        CaretMoved
        If dbl Then
            RenderDoc: needRender = 0
            DlgPicture
        End If
        Exit Sub
    End If
    p = HitTest(mx - viewL - PADL + scrollX, my - viewT + scrollY)
    eol = hitEOL
    t# = Timer(.001)
    If t# - lastClickT < 0.45 And Abs(mx - lastClickX) < 5 And Abs(my - lastClickY) < 5 Then
        clickCount = clickCount + 1
        If clickCount > 3 Then clickCount = 1
    Else
        clickCount = 1
    End If
    lastClickT = t#: lastClickX = mx: lastClickY = my
    If shift Then
        caret = p
    Else
        anchor = p: caret = p
    End If
    caretEOL = eol
    If clickCount = 2 Then
        a = p: b = p
        If IsWordCh(Doc(p).c) Then
            Do While a > 0
                If IsWordCh(Doc(a - 1).c) = 0 Then Exit Do
                a = a - 1
            Loop
            Do While b < nC - 1
                If IsWordCh(Doc(b).c) = 0 Then Exit Do
                b = b + 1
            Loop
            Do While b < nC - 1
                If Doc(b).c <> 32 Then Exit Do
                b = b + 1
            Loop
        ElseIf Doc(p).c <> 13 Then
            b = p + 1
        End If
        anchor = a: caret = b: caretEOL = 0
    ElseIf clickCount = 3 Then
        anchor = ParaStart(p)
        caret = ParaEnd(p) + 1
        If caret > nC - 1 Then caret = nC - 1
        caretEOL = 0
    End If
    dragSel = -1
    stickyX = -1
    CaretMoved
End Sub

Sub OpenMenu (m, byKey)
    If curCursor Then
        _MouseShow "DEFAULT"
        curCursor = 0
    End If
    id = RunMenu(m, byKey)
    If id > 0 Then DoCommand id
End Sub

'--- scrollbars ------------------------------------------------------
Sub ScrollPress (which)
    If which = 1 Then
        L = viewH: sp = scrollY: total = docH: page = viewH: rel = my - viewT
    Else
        L = viewW: sp = scrollX: total = ContentW: page = viewW: rel = mx - viewL
    End If
    part = 0
    If rel < 16 Then
        part = 1
    ElseIf rel >= L - 16 Then
        part = 5
    Else
        ThumbGeom L - 32, sp, total, page, tp, tlen
        t = rel - 16
        If tlen = 0 Then
            part = 0
        ElseIf t < tp Then
            part = 2
        ElseIf t >= tp + tlen Then
            part = 4
        Else
            part = 3
            sbDragOff = t - tp
        End If
    End If
    sbDrag = which: sbPart = part
    If part <> 3 And part <> 0 Then ScrollStep which, part
    sbRepeatT = Timer(.001) + 0.35
End Sub

Sub ScrollStep (which, part)
    If which = 1 Then
        Select Case part
            Case 1: scrollY = scrollY - 16
            Case 2: scrollY = scrollY - (viewH - 16)
            Case 4: scrollY = scrollY + (viewH - 16)
            Case 5: scrollY = scrollY + 16
        End Select
    Else
        Select Case part
            Case 1: scrollX = scrollX - 16
            Case 2: scrollX = scrollX - (viewW - 16)
            Case 4: scrollX = scrollX + (viewW - 16)
            Case 5: scrollX = scrollX + 16
        End Select
    End If
    ClampScroll
    needRender = -1
End Sub

Sub ScrollDragMove
    If sbDrag = 1 Then
        L = viewH: total = docH: page = viewH: rel = my - viewT: cur = scrollY
    Else
        L = viewW: total = ContentW: page = viewW: rel = mx - viewL: cur = scrollX
    End If
    If sbPart = 3 Then
        ThumbGeom L - 32, cur, total, page, tp, tlen
        avail = L - 32 - tlen
        If avail > 0 Then
            np = (rel - 16 - sbDragOff) * (total - page) \ avail
            If sbDrag = 1 Then scrollY = np Else scrollX = np
            ClampScroll
            needRender = -1
        End If
    ElseIf sbPart <> 0 Then
        If Timer(.001) > sbRepeatT Then
            ScrollStep sbDrag, sbPart
            sbRepeatT = Timer(.001) + 0.05
        End If
    End If
End Sub

Sub ThumbGeom (tl, sp, total, page, tp, tlen)
    tp = 0: tlen = 0
    If total <= page Or tl < 8 Then Exit Sub
    tlen = tl * page \ total
    If tlen < 8 Then tlen = 8
    If tlen > tl Then tlen = tl
    rng = total - page
    tp = (tl - tlen) * sp \ rng
    If tp < 0 Then tp = 0
    If tp > tl - tlen Then tp = tl - tlen
End Sub

'--- ruler -----------------------------------------------------------
Sub RulerPress
    If needLayout Then DoLayout: needLayout = 0
    zx = viewL + PADL - scrollX
    pe = ParaEnd(caret)
    li = Doc(pe).li \ 15: ri = Doc(pe).ri \ 15: fi = Doc(pe).fi \ 15
    rw = RulerWidth
    xF = zx + li + fi: xL = zx + li: xR = zx + rw - ri
    by1 = rulY + 5: by2 = rulY + 21
    which = 0
    If Abs(mx - xF) <= 5 And my <= by1 + 6 Then which = 1
    If which = 0 And Abs(mx - xL) <= 5 And my >= by2 Then which = 3
    If which = 0 And Abs(mx - xL) <= 5 And my >= by2 - 6 Then which = 2
    If which = 0 And Abs(mx - xR) <= 5 And my >= by2 - 6 Then which = 4
    If which = 0 Then
        ' tab stops: click to add, drag to move, drag off the ruler to remove
        If my >= by1 And my <= by2 + 4 And mx >= zx And mx <= zx + rw Then
            tabBase$ = TabList$(Doc(pe).tb)
            For j = 1 To Len(tabBase$) \ 4
                tp = CVL(Mid$(tabBase$, j * 4 - 3, 4))
                If Abs(zx + tp \ 15 - mx) <= 4 Then
                    tabBase$ = TabRemove$(tabBase$, tp)
                    Exit For
                End If
            Next
            BeginEdit 0
            modified = -1
            rulerDrag = 5
            RulerDragMove
        End If
        Exit Sub
    End If
    BeginEdit 0
    modified = -1
    rulerDrag = which
    RulerDragMove
End Sub

Sub RulerDragMove
    zx = viewL + PADL - scrollX
    rw = RulerWidth
    v = mx - zx
    If v < 0 Then v = 0
    If v > rw Then v = rw
    v = ((v + 3) \ 6) * 6
    If rulerDrag = 5 Then
        If my < rulY - 8 Or my > rulY + rulH + 8 Or v <= 0 Then
            SetSelTabs tabBase$
            statusMsg$ = "Release to remove the tab stop."
        Else
            SetSelTabs TabAdd$(tabBase$, v * 15)
            statusMsg$ = "Tab stop at " + FmtUnits$(v * 15)
        End If
        needLayout = -1: needRender = -1
        Exit Sub
    End If
    pe = ParaEnd(caret)
    li = Doc(pe).li: ri = Doc(pe).ri: fi = Doc(pe).fi
    tv = v * 15
    Select Case rulerDrag
        Case 1
            fi = tv - li
        Case 2
            absF = li + fi
            li = tv
            fi = absF - li
        Case 3
            li = tv
        Case 4
            ri = (rw - v) * 15
    End Select
    If li < 0 Then li = 0
    If li + fi < 0 Then fi = -li
    If ri < 0 Then ri = 0
    If li > 30000 Then li = 30000
    If ri > 30000 Then ri = 30000
    If fi > 30000 Then fi = 30000
    SelParaRange pe1, pe2
    For k = pe1 To pe2
        If Doc(k).c = 13 Then
            Doc(k).li = li: Doc(k).ri = ri: Doc(k).fi = fi
        End If
    Next
    needLayout = -1
    needRender = -1
End Sub

'--- format bar drop-downs ------------------------------------------
Sub DropFontCombo
    For i = 1 To nFace
        popItem$(i - 1) = faceName$(i)
    Next
    r = PopupList(cbFontX, cbY + 21, cbFontW + 70, nFace, insF - 1, 0)
    If r >= 0 Then ApplyChar 1, r + 1
End Sub

Sub DropSizeCombo
    n = FillPop(SizeList$)
    cur = 2
    For i = 0 To n - 1
        If Val(popItem$(i)) * 2 = insSz Then cur = i
    Next
    r = PopupList(cbSizeX, cbY + 21, cbSizeW + 12, n, cur, 0)
    If r >= 0 Then ApplyChar 2, Val(popItem$(r)) * 2
End Sub

Sub DropScript
    popItem$(0) = "Western"
    r = PopupList(cbScrX, cbY + 21, cbScrW, 1, 0, 0)
End Sub

Sub DropColor
    cur = 0
    For i = 0 To 15
        popItem$(i) = palName$(i)
        popCol(i) = palRGB(i)
        If palRGB(i) = insCo Then cur = i
    Next
    px = 0: py = 0
    For b = 1 To nBtn
        If bId(b) = 1004 Then px = bX(b): py = bY(b) + bH(b)
    Next
    r = PopupList(px, py, 130, 16, cur, 1)
    If r >= 0 Then ApplyChar 3, palRGB(r)
End Sub

Function SizeList$
    SizeList$ = "8,9,10,11,12,14,16,18,20,22,24,26,28,36,48,72"
End Function

Function FillPop (s$)
    n = 0
    Do
        t$ = Piece$(s$, n)
        If t$ = "" Or n > 299 Then Exit Do
        popItem$(n) = t$
        n = n + 1
    Loop
    FillPop = n
End Function

'=====================================================================
'  KEYBOARD
'=====================================================================
Sub HandleKeys
    Do
        k = _KeyHit
        If k = 0 Then Exit Do
        If k > 0 Then ProcessKey k
        If quitApp Then Exit Do
    Loop
End Sub

Sub ProcessKey (k)
    If k >= 100000 Then Exit Sub
    ctrl = _KeyDown(100305) Or _KeyDown(100306)
    shift = _KeyDown(100303) Or _KeyDown(100304)
    alt = _KeyDown(100307) Or _KeyDown(100308)
    Select Case k
        Case 29440: k = 19200: ctrl = -1
        Case 29696: k = 19712: ctrl = -1
        Case 30464: k = 18176: ctrl = -1
        Case 29952: k = 20224: ctrl = -1
        Case 37632: k = 21248: ctrl = -1
        Case 37376: k = 20992: ctrl = -1
        Case 3840: k = 9: shift = -1
    End Select
    blinkT = Timer(.001)

    If ctrl <> 0 And alt <> 0 Then
        ' AltGr characters such as the euro sign
        c = MapTyped(k)
        If c >= 32 Then TypeChar c
        Exit Sub
    End If
    If useFrame <> 0 And (k = 18432 Or k = 20480 Or k = 19200 Or k = 19712) Then
        If GetAsyncKeyState(&H5B) < 0 Or GetAsyncKeyState(&H5C) < 0 Then
            Select Case k
                Case 19200: KeySnap 1
                Case 19712: KeySnap 2
                Case 18432: KeySnap 3
                Case 20480: KeySnap 4
            End Select
            Exit Sub
        End If
    End If
    If alt <> 0 And k = 13 Then
        If SelPic >= 0 Then DlgPicture
        Exit Sub
    End If
    If alt <> 0 And k = 32 Then
        If useFrame Then OpenSysMenu
        Exit Sub
    End If
    If alt Then
        L = AltLetter(k)
        If L > 0 Then
            m = MenuByMnemonic(L)
            If m > 0 Then OpenMenu m, -1
        End If
        Exit Sub
    End If
    If ctrl Then
        L = 0
        If k >= 1 And k <= 26 Then L = k + 64
        ' 8 / 9 / 13 can mean Ctrl+H / Ctrl+I / Ctrl+M or Backspace / Tab / Enter
        If k = 8 Then
            If _KeyDown(104) = 0 And _KeyDown(72) = 0 Then L = 0
        End If
        If k = 9 Then
            If _KeyDown(105) = 0 And _KeyDown(73) = 0 Then L = 0
        End If
        If k = 13 Then L = 0
        If k >= 65 And k <= 90 Then L = k
        If k >= 97 And k <= 122 Then L = k - 32
        If L > 0 Then
            Select Case Chr$(L)
                Case "N": DoCommand 101
                Case "O": DoCommand 102
                Case "S": DoCommand 103
                Case "P": DoCommand 105
                Case "Z": DoCommand 201
                Case "X": DoCommand 202
                Case "C": DoCommand 203
                Case "V": DoCommand 204
                Case "A": DoCommand 207
                Case "F": DoCommand 208
                Case "H": DoCommand 210
                Case "B": DoCommand 1001
                Case "I": DoCommand 1002
                Case "U": DoCommand 1003
                Case "L": DoCommand 1011
                Case "E": DoCommand 1012
                Case "R": DoCommand 1013
            End Select
            Exit Sub
        End If
    End If

    Select Case k
        Case 8: DoBackspace ctrl
        Case 9: TypeChar 9
        Case 13: DoEnter
        Case 27
        Case 18432: MoveVert -1, shift
        Case 20480: MoveVert 1, shift
        Case 19200: MoveHoriz -1, shift, ctrl
        Case 19712: MoveHoriz 1, shift, ctrl
        Case 18176: MoveHomeEnd 0, shift, ctrl
        Case 20224: MoveHomeEnd -1, shift, ctrl
        Case 18688: MovePage -1, shift
        Case 20736: MovePage 1, shift
        Case 21248
            If shift Then DoCommand 202 Else DoDelete ctrl
        Case 20992
            If ctrl Then DoCommand 203
            If shift Then DoCommand 204
        Case 15104: DoCommand 602
        Case 15616: DoCommand 209
        Case 17408: OpenMenu 1, -1
        Case Else
            c = MapTyped(k)
            If c >= 32 Then TypeChar c
    End Select
End Sub

Function MapTyped (k)
    MapTyped = 0
    If k >= 32 And k <= 126 Then MapTyped = k: Exit Function
    If k >= 160 And k <= 255 Then MapTyped = k: Exit Function
    If k > 255 Then
        For i = 128 To 159
            If cpU(i) = k Then MapTyped = i: Exit Function
        Next
    End If
End Function

Function UpLetter (k)
    UpLetter = 0
    If k >= 97 And k <= 122 Then UpLetter = k - 32
    If k >= 65 And k <= 90 Then UpLetter = k
    If k >= 48 And k <= 57 Then UpLetter = k
End Function

Function AltLetter (k)
    r = UpLetter(k)
    If k > 255 And (k And 255) = 0 Then
        sc = k \ 256
        If sc >= 16 And sc <= 25 Then r = Asc(Mid$("QWERTYUIOP", sc - 15, 1))
        If sc >= 30 And sc <= 38 Then r = Asc(Mid$("ASDFGHJKL", sc - 29, 1))
        If sc >= 44 And sc <= 50 Then r = Asc(Mid$("ZXCVBNM", sc - 43, 1))
    End If
    AltLetter = r
End Function

'--- caret movement --------------------------------------------------
Sub MoveHoriz (d, shift, ctrl)
    If shift = 0 And caret <> anchor Then
        If d < 0 Then caret = MinL(caret, anchor) Else caret = MaxL(caret, anchor)
        anchor = caret: caretEOL = 0: stickyX = -1
        CaretMoved
        Exit Sub
    End If
    If ctrl Then
        If d < 0 Then p = WordLeft(caret) Else p = WordRight(caret)
    Else
        p = caret + d
    End If
    If p < 0 Then p = 0
    If p > nC - 1 Then p = nC - 1
    caret = p
    If shift = 0 Then anchor = caret
    caretEOL = 0: stickyX = -1
    CaretMoved
End Sub

Sub MoveVert (d, shift)
    If needLayout Then DoLayout: needLayout = 0
    If stickyX < 0 Then stickyX = caretX
    L = caretLine + d
    If L < 0 Then L = 0
    If L > nL - 1 Then L = nL - 1
    p = IndexAtX(L, stickyX)
    caret = p: caretEOL = hitEOL
    If shift = 0 Then anchor = caret
    CaretMoved
End Sub

Sub MovePage (d, shift)
    If needLayout Then DoLayout: needLayout = 0
    If stickyX < 0 Then stickyX = caretX
    ty = caretY + d * (viewH - 16)
    L = LineAtY(ty)
    p = IndexAtX(L, stickyX)
    scrollY = scrollY + d * (viewH - 16)
    ClampScroll
    caret = p: caretEOL = hitEOL
    If shift = 0 Then anchor = caret
    needRender = -1
    CaretMoved
End Sub

Sub MoveHomeEnd (isEnd, shift, ctrl)
    If needLayout Then DoLayout: needLayout = 0
    eol = 0
    If ctrl Then
        If isEnd Then p = nC - 1 Else p = 0
    Else
        L = caretLine
        If isEnd Then
            e = Ln(L).e
            If Doc(e - 1).c = 13 Then
                p = e - 1
            Else
                p = e: eol = -1
            End If
        Else
            p = Ln(L).s
        End If
    End If
    caret = p: caretEOL = eol
    If shift = 0 Then anchor = caret
    stickyX = -1
    CaretMoved
End Sub

Function WordLeft (p)
    q = p - 1
    If q <= 0 Then WordLeft = 0: Exit Function
    Do While q > 0
        If Doc(q).c <> 32 Then Exit Do
        q = q - 1
    Loop
    If IsWordCh(Doc(q).c) Then
        Do While q > 0
            If IsWordCh(Doc(q - 1).c) = 0 Then Exit Do
            q = q - 1
        Loop
    End If
    WordLeft = q
End Function

Function WordRight (p)
    q = p
    If q >= nC - 1 Then WordRight = nC - 1: Exit Function
    If IsWordCh(Doc(q).c) Then
        Do While q < nC - 1
            If IsWordCh(Doc(q).c) = 0 Then Exit Do
            q = q + 1
        Loop
    ElseIf Doc(q).c <> 32 Then
        q = q + 1
    End If
    Do While q < nC - 1
        If Doc(q).c <> 32 Then Exit Do
        q = q + 1
    Loop
    WordRight = q
End Function

Function IsWordCh (c)
    r = 0
    If c >= 48 And c <= 57 Then r = -1
    If c >= 65 And c <= 90 Then r = -1
    If c >= 97 And c <= 122 Then r = -1
    If c = 95 Or c = 39 Or c = 146 Then r = -1
    If c >= 192 And c <= 255 And c <> 215 And c <> 247 Then r = -1
    If c = 138 Or c = 140 Or c = 142 Or c = 154 Or c = 156 Or c = 158 Or c = 159 Then r = -1
    IsWordCh = r
End Function

'=====================================================================
'  EDITING
'=====================================================================
Sub CaretMoved
    blinkT = Timer(.001)
    needRender = -1
    lastOp = 0
    insLock = 0
    SyncInsAttrs
    If needLayout Then
        wantCaret = -1
    Else
        UpdateCaretPos
        EnsureCaretVisible
    End If
End Sub

Sub SyncInsAttrs
    If insLock Then Exit Sub
    If nC = 0 Then Exit Sub
    If caret > nC - 1 Then caret = nC - 1
    If anchor > nC - 1 Then anchor = nC - 1
    If caret <> anchor Then
        k = MinL(caret, anchor)
    Else
        k = caret
        If caret > 0 Then
            If Doc(caret - 1).c <> 13 Then k = caret - 1
        End If
    End If
    insF = Doc(k).f: insSz = Doc(k).sz: insSt = Doc(k).st: insCo = Doc(k).co
    If insF < 1 Or insF > nFace Then insF = defFace
    If insSz < 2 Then insSz = 20
End Sub

Sub SyncFrom (a)
    insF = Doc(a).f: insSz = Doc(a).sz: insSt = Doc(a).st: insCo = Doc(a).co
    insLock = -1
End Sub

Sub BeginEdit (kind)
    If kind > 0 And lastOp = kind And caret = lastTypePos And caret = anchor Then
        ' keep typing in the same undo step
    Else
        PushUndo
    End If
    lastOp = kind
End Sub

Sub AfterEdit
    needLayout = -1: wantCaret = -1: needRender = -1
    modified = -1
    docTextOK = 0
    blinkT = Timer(.001)
    If caret > nC - 1 Then caret = nC - 1
    If anchor > nC - 1 Then anchor = nC - 1
    If caret < 0 Then caret = 0
    If anchor < 0 Then anchor = 0
    SyncInsAttrs
End Sub

Sub MakeRoom (p, n)
    need = nC + n
    If need > UBound(Doc) Then
        nu = UBound(Doc) * 2 + 1
        Do While nu < need
            nu = nu * 2 + 1
        Loop
        ReDim _Preserve Doc(0 To nu) As ChT
    End If
    For k = nC - 1 To p Step -1
        Doc(k + n) = Doc(k)
    Next
    nC = nC + n
End Sub

Sub DeleteRange (a, b)
    bb = b
    If bb > nC - 1 Then bb = nC - 1
    If bb <= a Then Exit Sub
    ' merged paragraphs keep the first paragraph's formatting
    firstCR = -1
    For k = a To bb - 1
        If Doc(k).c = 13 Then firstCR = k: Exit For
    Next
    If firstCR >= 0 Then
        pe = ParaEnd(bb)
        Doc(pe).al = Doc(firstCR).al: Doc(pe).li = Doc(firstCR).li
        Doc(pe).ri = Doc(firstCR).ri: Doc(pe).fi = Doc(firstCR).fi
        Doc(pe).bu = Doc(firstCR).bu: Doc(pe).tb = Doc(firstCR).tb
    End If
    n = bb - a
    For k = bb To nC - 1
        Doc(k - n) = Doc(k)
    Next
    nC = nC - n
End Sub

Sub DeleteSel
    a = MinL(caret, anchor): b = MaxL(caret, anchor)
    DeleteRange a, b
    caret = a: anchor = a
End Sub

Sub SetCharRec (k, c)
    Doc(k).c = c: Doc(k).f = insF: Doc(k).sz = insSz: Doc(k).st = insSt: Doc(k).co = insCo
    Doc(k).al = 0: Doc(k).li = 0: Doc(k).ri = 0: Doc(k).fi = 0: Doc(k).bu = 0: Doc(k).tb = 0
End Sub

Sub TypeChar (c)
    BeginEdit 1
    If caret <> anchor Then DeleteSel
    MakeRoom caret, 1
    SetCharRec caret, c
    caret = caret + 1: anchor = caret: caretEOL = 0: stickyX = -1
    lastTypePos = caret
    AfterEdit
End Sub

Sub InsertTyped (s$)
    If s$ = "" Then Exit Sub
    BeginEdit 0
    If caret <> anchor Then DeleteSel
    InsertPlainAt caret, s$
    caret = caret + Len(s$): anchor = caret: caretEOL = 0: stickyX = -1
    AfterEdit
End Sub

Sub DoEnter
    pe = ParaEnd(caret)
    If Doc(pe).bu <> 0 And caret = anchor And ParaStart(caret) = pe Then
        ' Enter on an empty bulleted line ends the list
        BeginEdit 0
        Doc(pe).bu = 0: Doc(pe).li = 0: Doc(pe).fi = 0
        AfterEdit
        Exit Sub
    End If
    BeginEdit 0
    If caret <> anchor Then DeleteSel
    pe = ParaEnd(caret)
    MakeRoom caret, 1
    SetCharRec caret, 13
    src = pe + 1
    Doc(caret).al = Doc(src).al: Doc(caret).li = Doc(src).li: Doc(caret).ri = Doc(src).ri
    Doc(caret).fi = Doc(src).fi: Doc(caret).bu = Doc(src).bu: Doc(caret).tb = Doc(src).tb
    caret = caret + 1: anchor = caret: caretEOL = 0: stickyX = -1
    If Doc(caret).c = 13 Then
        ' new empty paragraph inherits the current typing format
        Doc(caret).f = insF: Doc(caret).sz = insSz: Doc(caret).st = insSt: Doc(caret).co = insCo
    End If
    AfterEdit
End Sub

Sub DoBackspace (ctrl)
    If caret <> anchor Then
        BeginEdit 0
        DeleteSel
        AfterEdit
        Exit Sub
    End If
    If caret = 0 Then Exit Sub
    If ParaStart(caret) = caret Then
        pe = ParaEnd(caret)
        If Doc(pe).bu <> 0 Then
            BeginEdit 0
            Doc(pe).bu = 0: Doc(pe).li = 0: Doc(pe).fi = 0
            AfterEdit
            Exit Sub
        End If
    End If
    a = caret - 1
    If ctrl Then a = WordLeft(caret)
    BeginEdit 2
    DeleteRange a, caret
    caret = a: anchor = a: caretEOL = 0: stickyX = -1
    lastTypePos = caret
    AfterEdit
End Sub

Sub DoDelete (ctrl)
    If caret <> anchor Then
        BeginEdit 0
        DeleteSel
        AfterEdit
        Exit Sub
    End If
    If caret >= nC - 1 Then Exit Sub
    b = caret + 1
    If ctrl Then b = WordRight(caret)
    If b > nC - 1 Then b = nC - 1
    BeginEdit 3
    DeleteRange caret, b
    anchor = caret: caretEOL = 0
    lastTypePos = caret
    AfterEdit
End Sub

Sub InsertPlainAt (pos0, s$)
    n = Len(s$)
    If n = 0 Then Exit Sub
    pe = ParaEnd(pos0)
    pal = Doc(pe).al: pli = Doc(pe).li: pri = Doc(pe).ri: pfi = Doc(pe).fi: pbu = Doc(pe).bu: ptb = Doc(pe).tb
    MakeRoom pos0, n
    For j = 0 To n - 1
        k = pos0 + j
        Doc(k).c = Asc(s$, j + 1)
        Doc(k).f = insF: Doc(k).sz = insSz: Doc(k).st = insSt: Doc(k).co = insCo
        Doc(k).al = pal: Doc(k).li = pli: Doc(k).ri = pri: Doc(k).fi = pfi: Doc(k).bu = pbu: Doc(k).tb = ptb
    Next
End Sub

Function ParaEnd (p)
    q = p
    If q < 0 Then q = 0
    If q > nC - 1 Then q = nC - 1
    Do While Doc(q).c <> 13
        q = q + 1
    Loop
    ParaEnd = q
End Function

Function ParaStart (p)
    q = p
    If q > nC - 1 Then q = nC - 1
    Do While q > 0
        If Doc(q - 1).c = 13 Then Exit Do
        q = q - 1
    Loop
    ParaStart = q
End Function

Sub SelParaRange (pe1, pe2)
    a = MinL(caret, anchor): b = MaxL(caret, anchor)
    If b > a Then b = b - 1
    pe1 = ParaEnd(a): pe2 = ParaEnd(b)
End Sub

'--- formatting ------------------------------------------------------
Sub ApplyChar (fld, v)
    If caret <> anchor Then
        BeginEdit 0
        a = MinL(caret, anchor): b = MaxL(caret, anchor)
        For k = a To b - 1
            Select Case fld
                Case 1: Doc(k).f = v
                Case 2: Doc(k).sz = v
                Case 3: Doc(k).co = v
                Case 4: Doc(k).st = Doc(k).st Or v
                Case 5: Doc(k).st = Doc(k).st And Not v
            End Select
        Next
        AfterEdit
    Else
        Select Case fld
            Case 1: insF = v
            Case 2: insSz = v
            Case 3: insCo = v
            Case 4: insSt = insSt Or v
            Case 5: insSt = insSt And Not v
        End Select
        insLock = -1
        ApplyToEmptyPara
        needRender = -1
    End If
End Sub

Sub ApplyToEmptyPara
    If Doc(caret).c = 13 And ParaStart(caret) = caret Then
        Doc(caret).f = insF: Doc(caret).sz = insSz: Doc(caret).st = insSt: Doc(caret).co = insCo
        needLayout = -1: modified = -1
    End If
End Sub

Sub ToggleStyle (bit)
    If (insSt And bit) <> 0 Then ApplyChar 5, bit Else ApplyChar 4, bit
End Sub

Sub SetAlign (v)
    BeginEdit 0
    SelParaRange pe1, pe2
    For k = pe1 To pe2
        If Doc(k).c = 13 Then Doc(k).al = v
    Next
    AfterEdit
End Sub

Sub ToggleBullets
    pe = ParaEnd(caret)
    If Doc(pe).bu = 0 Then nv = -1 Else nv = 0
    BeginEdit 0
    SelParaRange pe1, pe2
    For k = pe1 To pe2
        If Doc(k).c = 13 Then
            Doc(k).bu = nv
            If nv Then
                If Doc(k).li = 0 And Doc(k).fi = 0 Then Doc(k).li = 360: Doc(k).fi = -360
            Else
                If Doc(k).li = 360 And Doc(k).fi = -360 Then Doc(k).li = 0: Doc(k).fi = 0
            End If
        End If
    Next
    AfterEdit
End Sub

'--- undo ------------------------------------------------------------
Sub PushUndo
    If nUndo >= MAXUNDO Then
        For i = 1 To MAXUNDO - 1
            undoS$(i) = undoS$(i + 1): undoCar(i) = undoCar(i + 1)
        Next
        nUndo = MAXUNDO - 1
    End If
    nUndo = nUndo + 1
    undoS$(nUndo) = SerRange$(0, nC)
    undoCar(nUndo) = caret
End Sub

Sub DoUndo
    If nUndo = 0 Then Exit Sub
    s$ = undoS$(nUndo): c0 = undoCar(nUndo)
    undoS$(nUndo) = "": nUndo = nUndo - 1
    n = Len(s$) \ RECSZ
    If n < 1 Then Exit Sub
    If n > UBound(Doc) Then ReDim Doc(0 To n * 2) As ChT
    nC = n
    DeserAt s$, 0
    caret = c0
    If caret > nC - 1 Then caret = nC - 1
    If caret < 0 Then caret = 0
    anchor = caret: caretEOL = 0: lastOp = 0: insLock = 0
    needLayout = -1: wantCaret = -1: needRender = -1: modified = -1: docTextOK = 0
    SyncInsAttrs
End Sub

Function SerRange$ (a, b)
    n = b - a
    If n <= 0 Then SerRange$ = "": Exit Function
    s$ = Space$(n * RECSZ)
    p = 1
    For k = a To b - 1
        Mid$(s$, p, 2) = MKI$(Doc(k).c)
        Mid$(s$, p + 2, 2) = MKI$(Doc(k).f)
        Mid$(s$, p + 4, 2) = MKI$(Doc(k).sz)
        Mid$(s$, p + 6, 2) = MKI$(Doc(k).st)
        Mid$(s$, p + 8, 4) = MKL$(Doc(k).co)
        Mid$(s$, p + 12, 2) = MKI$(Doc(k).al)
        Mid$(s$, p + 14, 2) = MKI$(Doc(k).li)
        Mid$(s$, p + 16, 2) = MKI$(Doc(k).ri)
        Mid$(s$, p + 18, 2) = MKI$(Doc(k).fi)
        Mid$(s$, p + 20, 2) = MKI$(Doc(k).bu)
        Mid$(s$, p + 22, 4) = MKL$(Doc(k).tb)
        p = p + RECSZ
    Next
    SerRange$ = s$
End Function

Sub DeserAt (s$, pos0)
    n = Len(s$) \ RECSZ
    p = 1
    For j = 0 To n - 1
        k = pos0 + j
        Doc(k).c = CVI(Mid$(s$, p, 2))
        Doc(k).f = CVI(Mid$(s$, p + 2, 2))
        Doc(k).sz = CVI(Mid$(s$, p + 4, 2))
        Doc(k).st = CVI(Mid$(s$, p + 6, 2))
        Doc(k).co = CVL(Mid$(s$, p + 8, 4))
        Doc(k).al = CVI(Mid$(s$, p + 12, 2))
        Doc(k).li = CVI(Mid$(s$, p + 14, 2))
        Doc(k).ri = CVI(Mid$(s$, p + 16, 2))
        Doc(k).fi = CVI(Mid$(s$, p + 18, 2))
        Doc(k).bu = CVI(Mid$(s$, p + 20, 2))
        Doc(k).tb = CVL(Mid$(s$, p + 22, 4))
        p = p + RECSZ
    Next
End Sub

'--- clipboard -------------------------------------------------------
Function PlainRange$ (a, b)
    n = 0
    For k = a To b - 1
        If Doc(k).c = 13 Then n = n + 2 Else n = n + 1
        If Doc(k).c = 1 Then n = n - 1
    Next
    s$ = Space$(n): p = 1
    For k = a To b - 1
        If Doc(k).c = 13 Then
            Mid$(s$, p, 2) = Chr$(13) + Chr$(10)
            p = p + 2
        ElseIf Doc(k).c = 1 Then
            ' pictures have no text form
        Else
            Asc(s$, p) = Doc(k).c
            p = p + 1
        End If
    Next
    PlainRange$ = s$
End Function

Function CleanText$ (t$)
    L = Len(t$)
    s$ = Space$(L): n = 0: i = 1
    Do While i <= L
        c = Asc(t$, i)
        If c = 13 Then
            n = n + 1: Asc(s$, n) = 13
            If i < L Then
                If Asc(t$, i + 1) = 10 Then i = i + 1
            End If
        ElseIf c = 10 Then
            n = n + 1: Asc(s$, n) = 13
        ElseIf c = 9 Or c >= 32 Then
            n = n + 1: Asc(s$, n) = c
        End If
        i = i + 1
    Loop
    CleanText$ = Left$(s$, n)
End Function

Sub DoCopy
    If caret = anchor Then Exit Sub
    a = MinL(caret, anchor): b = MaxL(caret, anchor)
    clipRich$ = SerRange$(a, b)
    clipPlain$ = PlainRange$(a, b)
    sp = SelPic
    If sp >= 0 Then
        id = Doc(sp).tb
        If id >= 1 And id <= nPic Then
            If picImg(id) < -1 Then _ClipboardImage = picImg(id)
        End If
    Else
        _Clipboard$ = clipPlain$
    End If
    If isWin Then clipSeq = GetClipboardSequenceNumber
    clipHas = -1
End Sub

Sub DoCut
    If caret = anchor Then Exit Sub
    DoCopy
    BeginEdit 0
    DeleteSel
    AfterEdit
End Sub

Sub DoPaste
    ' 1) something copied inside InkPad and still on the Clipboard
    ours = 0
    If clipRich$ <> "" Then
        If isWin Then
            If GetClipboardSequenceNumber = clipSeq Then ours = -1
        Else
            If _Clipboard$ = clipPlain$ Then ours = -1
        End If
    End If
    If ours Then
        BeginEdit 0
        If caret <> anchor Then DeleteSel
        n = Len(clipRich$) \ RECSZ
        MakeRoom caret, n
        DeserAt clipRich$, caret
        caret = caret + n
        anchor = caret: caretEOL = 0: stickyX = -1
        AfterEdit
        Exit Sub
    End If
    t$ = ClipText$
    ' 2) a picture from another program (browsers may add its web address as text)
    If t$ = "" Or LooksLikeLink(t$) <> 0 Then
        img = ReadClipPicture
        If img < -1 Then
            id = AddPic(img, clipImgData$, clipImgFmt)
            clipImgData$ = ""
            If id > 0 Then InsertPicture id
            Exit Sub
        End If
        If t$ = "" Then
            r = _MessageBox(APPNAME, "InkPad could not find a picture it can read on the Clipboard." + Chr$(10) + Chr$(10) + clipDiag$, "ok", "warning")
            _KeyClear
            Exit Sub
        End If
    End If
    ' 3) plain text
    If t$ = "" Then Exit Sub
    BeginEdit 0
    If caret <> anchor Then DeleteSel
    u$ = CleanText$(t$)
    InsertPlainAt caret, u$
    caret = caret + Len(u$)
    anchor = caret: caretEOL = 0: stickyX = -1
    AfterEdit
End Sub

Function ClipHasImage
    ClipHasImage = 0
    If isWin = 0 Then Exit Function
    If IsClipboardFormatAvailable(8) <> 0 Or IsClipboardFormatAvailable(17) <> 0 Or IsClipboardFormatAvailable(2) <> 0 Then ClipHasImage = -1
End Function

' True for a single web/file address (what browsers put beside a copied image)
Function LooksLikeLink (t$)
    LooksLikeLink = 0
    u$ = LCase$(LTrim$(RTrim$(t$)))
    If InStr(u$, " ") > 0 Or InStr(u$, Chr$(13)) > 0 Or InStr(u$, Chr$(10)) > 0 Then Exit Function
    If Left$(u$, 7) = "http://" Or Left$(u$, 8) = "https://" Or Left$(u$, 5) = "file:" Or Left$(u$, 5) = "data:" Then LooksLikeLink = -1
End Function

'--- find / replace --------------------------------------------------
Sub BuildDocText
    If docTextOK Then Exit Sub
    docText$ = Space$(nC)
    For k = 0 To nC - 1
        Asc(docText$, k + 1) = Doc(k).c
    Next
    docTextOK = -1
End Sub

Function FindFrom (startIdx)
    FindFrom = -1
    If findStr$ = "" Then Exit Function
    BuildDocText
    hay$ = docText$: nd$ = findStr$
    If findCase = 0 Then
        hay$ = UCase$(hay$): nd$ = UCase$(nd$)
    End If
    p = startIdx + 1
    If p < 1 Then p = 1
    Do
        If p > Len(hay$) Then Exit Function
        q = InStr(p, hay$, nd$)
        If q = 0 Then Exit Function
        ok = -1
        If findWord Then
            If q > 1 Then
                If IsWordCh(Asc(hay$, q - 1)) Then ok = 0
            End If
            e = q + Len(nd$)
            If e <= Len(hay$) Then
                If IsWordCh(Asc(hay$, e)) Then ok = 0
            End If
        End If
        If ok Then FindFrom = q - 1: Exit Function
        p = q + 1
    Loop
End Function

Sub DoFindNext (fromIdx)
    If findStr$ = "" Then Exit Sub
    p = FindFrom(fromIdx)
    If p < 0 And fromIdx > 0 Then p = FindFrom(0)
    If p < 0 Then
        r = _MessageBox(APPNAME, APPNAME + " has finished searching the document.", "ok", "info")
        _KeyClear
        Exit Sub
    End If
    anchor = p: caret = p + Len(findStr$): caretEOL = 0: stickyX = -1
    CaretMoved
End Sub

Sub ReplaceOne
    If caret <> anchor Then
        a = MinL(caret, anchor): b = MaxL(caret, anchor)
        t$ = PlainRange$(a, b): u$ = findStr$
        If findCase = 0 Then
            t$ = UCase$(t$): u$ = UCase$(u$)
        End If
        If t$ = u$ Then
            BeginEdit 0
            SyncFrom a
            DeleteRange a, b
            InsertPlainAt a, replStr$
            caret = a + Len(replStr$): anchor = caret
            AfterEdit
        End If
    End If
    DoFindNext MaxL(caret, anchor)
End Sub

Sub ReplaceAll
    If findStr$ = "" Then Exit Sub
    BeginEdit 0
    cnt = 0: p = 0
    lf = Len(findStr$): lr = Len(replStr$)
    Do
        q = FindFrom(p)
        If q < 0 Then Exit Do
        SyncFrom q
        DeleteRange q, q + lf
        InsertPlainAt q, replStr$
        docTextOK = 0
        p = q + lr
        cnt = cnt + 1
        If cnt > 100000 Then Exit Do
    Loop
    If cnt > 0 Then
        caret = p: anchor = p
        AfterEdit
    End If
    r = _MessageBox(APPNAME, APPNAME + " has finished searching the document." + Chr$(10) + NumS$(cnt) + " replacement(s) made.", "ok", "info")
    _KeyClear
End Sub

'=====================================================================
'  COMMANDS
'=====================================================================
Sub DoCommand (id)
    Select Case id
        Case 101
            If ConfirmDiscard Then NewDocument
        Case 102: CmdOpen
        Case 103: r = SaveCurrent
        Case 104: r = SaveAsFn
        Case 109
            If ConfirmDiscard Then quitApp = -1
        Case 111 To 114
            f$ = recent$(id - 110)
            If f$ <> "" Then
                If _FileExists(f$) Then
                    If ConfirmDiscard Then LoadDocument f$
                Else
                    r = _MessageBox(APPNAME, "Cannot find " + f$, "ok", "warning")
                End If
            End If
        Case 201: DoUndo
        Case 202: DoCut
        Case 203: DoCopy
        Case 204: DoPaste
        Case 206
            If caret <> anchor Then
                BeginEdit 0
                DeleteSel
                AfterEdit
            End If
        Case 207
            anchor = 0: caret = nC - 1: caretEOL = 0
            CaretMoved
        Case 208: DlgFind 0
        Case 209
            If findStr$ = "" Then DlgFind 0 Else DoFindNext MaxL(caret, anchor)
        Case 210: DlgFind -1
        Case 301: showTB = Not showTB: ViewChanged
        Case 302: showFB = Not showFB: ViewChanged
        Case 303: showRuler = Not showRuler: ViewChanged
        Case 304: showSB = Not showSB: ViewChanged
        Case 305: DlgOptions
        Case 401: DlgDateTime
        Case 501: DlgFont
        Case 502, 1021: ToggleBullets
        Case 503: DlgPara
        Case 601, 602: DlgAbout
        Case 105: DlgPrint
        Case 106: RunPreview
        Case 107: DlgPageSetup
        Case 504: DlgTabs
        Case 403: CmdInsertPicture
        Case 212: DlgPicture
        Case 701: DoRestoreWin
        Case 704: DoMinimize
        Case 705: DoMaximize
        Case 706: exitPending = -1
        Case 1001: ToggleStyle 1
        Case 1002: ToggleStyle 2
        Case 1003: ToggleStyle 4
        Case 1004: DropColor
        Case 1011: SetAlign 0
        Case 1012: SetAlign 1
        Case 1013: SetAlign 2
    End Select
End Sub

Sub ViewChanged
    ComputeUI
    needLayout = -1: needRender = -1
    SaveSettings
End Sub

Function ConfirmDiscard
    ConfirmDiscard = -1
    If modified = 0 Then Exit Function
    r = _MessageBox(APPNAME, "Save changes to " + DocName$ + "?", "yesnocancel", "warning")
    _KeyClear
    If r = 0 Then ConfirmDiscard = 0: Exit Function
    If r = 1 Then
        If SaveCurrent = 0 Then ConfirmDiscard = 0
    End If
End Function

Sub CmdOpen
    If ConfirmDiscard = 0 Then Exit Sub
    f$ = _OpenFileDialog$("Open", "", "*.rtf|*.txt|*.*", "Rich Text and Text documents", 0)
    _KeyClear
    If f$ = "" Then Exit Sub
    LoadDocument f$
End Sub

Function SaveCurrent
    If docPath$ = "" Then
        SaveCurrent = SaveAsFn
    Else
        SaveCurrent = WriteFile(docPath$)
    End If
End Function

Function SaveAsFn
    SaveAsFn = 0
    d$ = docPath$
    If d$ = "" Then d$ = "Document.rtf"
    f$ = _SaveFileDialog$("Save As", d$, "*.rtf|*.txt", "Rich Text Format (RTF) or Text Document (TXT)")
    _KeyClear
    If f$ = "" Then Exit Function
    ext$ = LCase$(ExtOf$(f$))
    If ext$ = "" Then f$ = f$ + ".rtf": ext$ = "rtf"
    If ext$ = "txt" Then
        r = _MessageBox(APPNAME, "You are about to save the document in a Text-Only format, which will remove all formatting. Are you sure you want to do this?", "yesno", "warning")
        _KeyClear
        If r = 0 Then Exit Function
    End If
    If WriteFile(f$) Then
        docPath$ = f$
        AddRecent f$
        SetTitle
        SaveAsFn = -1
    End If
End Function

Function WriteFile (f$)
    If LCase$(ExtOf$(f$)) = "txt" Then SaveTXT f$ Else SaveRTF f$
    modified = 0
    WriteFile = -1
End Function

Sub NewDocument
    ResetPics
    nC = 0
    AppendRec 13, defFace, 20, 0, 0, 0, 0, 0, 0, 0
    docPath$ = "": modified = 0
    For i = 1 To MAXUNDO
        undoS$(i) = ""
    Next
    nUndo = 0
    caret = 0: anchor = 0: caretEOL = 0: stickyX = -1
    scrollX = 0: scrollY = 0
    insLock = 0: lastOp = 0: docTextOK = 0
    SyncInsAttrs
    SetTitle
    needLayout = -1: needRender = -1: wantCaret = -1
End Sub

Sub LoadDocument (f$)
    If _FileExists(f$) = 0 Then
        r = _MessageBox(APPNAME, "Cannot find " + f$, "ok", "warning")
        Exit Sub
    End If
    ff = FreeFile
    Open f$ For Binary As #ff
    s$ = Space$(LOF(ff))
    If Len(s$) > 0 Then Get #ff, 1, s$
    Close #ff
    ResetPics
    If Left$(s$, 5) = "{\rtf" Then LoadRTFText s$ Else LoadTXT s$
    If nC = 0 Then AppendRec 13, defFace, 20, 0, 0, 0, 0, 0, 0, 0
    docPath$ = f$: modified = 0
    For i = 1 To MAXUNDO
        undoS$(i) = ""
    Next
    nUndo = 0
    caret = 0: anchor = 0: caretEOL = 0: stickyX = -1
    scrollX = 0: scrollY = 0
    insLock = 0: lastOp = 0: docTextOK = 0
    SyncInsAttrs
    AddRecent f$
    SetTitle
    needLayout = -1: needRender = -1: wantCaret = -1
End Sub

Sub AppendRec (c, f, sz, st, co, al, li, ri, fi, bu)
    If nC > UBound(Doc) Then ReDim _Preserve Doc(0 To UBound(Doc) * 2 + 1) As ChT
    Doc(nC).c = c: Doc(nC).f = f: Doc(nC).sz = sz: Doc(nC).st = st: Doc(nC).co = co
    Doc(nC).al = al: Doc(nC).li = li: Doc(nC).ri = ri: Doc(nC).fi = fi: Doc(nC).bu = bu
    Doc(nC).tb = appendTb
    nC = nC + 1
End Sub

Sub SetTitle
    _Title DocName$ + " - " + APPNAME
End Sub

Function DocName$
    If docPath$ = "" Then DocName$ = "Document" Else DocName$ = FileOnly$(docPath$)
End Function

Function FileOnly$ (p$)
    a = _InStrRev(p$, "\")
    b = _InStrRev(p$, "/")
    If b > a Then a = b
    FileOnly$ = Mid$(p$, a + 1)
End Function

Function ExtOf$ (p$)
    f$ = FileOnly$(p$)
    d = _InStrRev(f$, ".")
    If d = 0 Then ExtOf$ = "" Else ExtOf$ = Mid$(f$, d + 1)
End Function

Function ShortPath$ (p$)
    If Len(p$) <= 42 Then
        ShortPath$ = p$
    Else
        ShortPath$ = Left$(p$, 3) + "...\" + FileOnly$(p$)
    End If
End Function

Sub WriteCrashLog (m$)
    ff = FreeFile
    Open _StartDir$ + pathSep$ + "InkPad-crash.txt" For Append As #ff
    Print #ff, Date$ + " " + Time$ + "  " + APPNAME + " " + APPVER + "  " + m$
    Close #ff
End Sub

Sub SaveRecovery
    SaveRTF _StartDir$ + pathSep$ + "InkPad-recovered.rtf"
End Sub

'=====================================================================
'  PLAIN TEXT FILES
'=====================================================================
Sub LoadTXT (src$)
    s$ = src$
    nC = 0
    f = courFace
    utf = 0
    If Left$(s$, 3) = Chr$(239) + Chr$(187) + Chr$(191) Then
        s$ = Mid$(s$, 4): utf = -1
    ElseIf LooksUtf8(s$) Then
        utf = -1
    End If
    n = Len(s$): p = 1
    Do While p <= n
        c = Asc(s$, p): p = p + 1
        If utf <> 0 And c >= 192 Then
            If c < 224 Then
                need = 1: cp = c And 31
            ElseIf c < 240 Then
                need = 2: cp = c And 15
            Else
                need = 3: cp = c And 7
            End If
            For q = 1 To need
                If p <= n Then
                    cp = cp * 64 + (Asc(s$, p) And 63)
                    p = p + 1
                End If
            Next
            c = UniToCp(cp)
        ElseIf utf <> 0 And c >= 128 Then
            c = 63
        End If
        Select Case c
            Case 13
                If p <= n Then
                    If Asc(s$, p) = 10 Then p = p + 1
                End If
                AppendRec 13, f, 20, 0, 0, 0, 0, 0, 0, 0
            Case 10
                AppendRec 13, f, 20, 0, 0, 0, 0, 0, 0, 0
            Case 9
                AppendRec 9, f, 20, 0, 0, 0, 0, 0, 0, 0
            Case Is < 32
            Case Else
                AppendRec c, f, 20, 0, 0, 0, 0, 0, 0, 0
        End Select
    Loop
    If nC = 0 Then
        AppendRec 13, f, 20, 0, 0, 0, 0, 0, 0, 0
    ElseIf Doc(nC - 1).c <> 13 Then
        AppendRec 13, f, 20, 0, 0, 0, 0, 0, 0, 0
    End If
End Sub

Function LooksUtf8 (s$)
    LooksUtf8 = 0
    n = Len(s$): p = 1: good = 0
    Do While p <= n
        c = Asc(s$, p)
        If c < 128 Then
            p = p + 1
        Else
            If c >= 194 And c <= 223 Then
                need = 1
            ElseIf c >= 224 And c <= 239 Then
                need = 2
            ElseIf c >= 240 And c <= 244 Then
                need = 3
            Else
                Exit Function
            End If
            If p + need > n Then Exit Function
            For q = 1 To need
                c2 = Asc(s$, p + q)
                If c2 < 128 Or c2 > 191 Then Exit Function
            Next
            p = p + need + 1
            good = good + 1
        End If
    Loop
    If good > 0 Then LooksUtf8 = -1
End Function

Function UniToCp (u)
    If u < 128 Or (u >= 160 And u <= 255) Then UniToCp = u: Exit Function
    For i = 128 To 159
        If cpU(i) = u Then UniToCp = i: Exit Function
    Next
    UniToCp = 63
End Function

Sub SaveTXT (f$)
    ff = FreeFile
    Open f$ For Output As #ff
    Close #ff
    ff = FreeFile
    Open f$ For Binary As #ff
    s$ = PlainRange$(0, nC - 1)
    If Len(s$) > 0 Then Put #ff, 1, s$
    Close #ff
End Sub

'=====================================================================
'  RTF FILES
'=====================================================================
Sub SaveRTF (f$)
    Dim used(0 To MAXFACE) As Long, cols(1 To 255) As Long
    nf = 0
    For k = 0 To nC - 1
        fa = Doc(k).f
        If fa < 1 Or fa > nFace Then fa = defFace: Doc(k).f = fa
        If used(fa) = 0 Then nf = nf + 1: used(fa) = nf
    Next
    symN = nf
    nco = 0
    For k = 0 To nC - 1
        v = Doc(k).co
        If v <> 0 Then
            fnd = 0
            For j = 1 To nco
                If cols(j) = v Then fnd = j: Exit For
            Next
            If fnd = 0 And nco < 255 Then nco = nco + 1: cols(nco) = v
        End If
    Next
    ff = FreeFile
    Open f$ For Output As #ff
    h$ = "{\rtf1\ansi\ansicpg1252\deff0\deflang2057{\fonttbl"
    For fa = 1 To nFace
        If used(fa) > 0 Then h$ = h$ + "{\f" + NumS$(used(fa) - 1) + "\fnil\fcharset0 " + faceName$(fa) + ";}"
    Next
    h$ = h$ + "{\f" + NumS$(symN) + "\fnil\fcharset2 Symbol;}}"
    Print #ff, h$
    If nco > 0 Then
        h$ = "{\colortbl ;"
        For j = 1 To nco
            v = cols(j)
            h$ = h$ + "\red" + NumS$((v \ 65536) And 255) + "\green" + NumS$((v \ 256) And 255) + "\blue" + NumS$(v And 255) + ";"
        Next
        Print #ff, h$ + "}"
    End If
    Print #ff, "{\*\generator " + APPNAME + " " + APPVER + ";}\viewkind4\uc1"
    cf = -1: cs = -1: cst = 0: cco = 0
    ps = 0
    Do While ps < nC
        pe = ParaEnd(ps)
        o$ = "\pard"
        If Doc(pe).bu <> 0 Then o$ = o$ + "{\pntext\f" + NumS$(symN) + "\'B7\tab}{\*\pn\pnlvlblt\pnf" + NumS$(symN) + "\pnindent0{\pntxtb\'B7}}"
        If Doc(pe).fi <> 0 Then o$ = o$ + "\fi" + NumS$(Doc(pe).fi)
        If Doc(pe).li <> 0 Then o$ = o$ + "\li" + NumS$(Doc(pe).li)
        If Doc(pe).ri <> 0 Then o$ = o$ + "\ri" + NumS$(Doc(pe).ri)
        If Doc(pe).al = 1 Then o$ = o$ + "\qc"
        If Doc(pe).al = 2 Then o$ = o$ + "\qr"
        tl$ = TabList$(Doc(pe).tb)
        For j = 1 To Len(tl$) \ 4
            o$ = o$ + "\tx" + NumS$(CVL(Mid$(tl$, j * 4 - 3, 4)))
        Next
        needSp = -1
        For k = ps To pe
            fm$ = ""
            rf = used(Doc(k).f) - 1
            If rf <> cf Then fm$ = fm$ + "\f" + NumS$(rf): cf = rf
            If Doc(k).sz <> cs Then fm$ = fm$ + "\fs" + NumS$(Doc(k).sz): cs = Doc(k).sz
            st = Doc(k).st
            If (st And 1) <> (cst And 1) Then
                If (st And 1) <> 0 Then fm$ = fm$ + "\b" Else fm$ = fm$ + "\b0"
            End If
            If (st And 2) <> (cst And 2) Then
                If (st And 2) <> 0 Then fm$ = fm$ + "\i" Else fm$ = fm$ + "\i0"
            End If
            If (st And 4) <> (cst And 4) Then
                If (st And 4) <> 0 Then fm$ = fm$ + "\ul" Else fm$ = fm$ + "\ulnone"
            End If
            If (st And 8) <> (cst And 8) Then
                If (st And 8) <> 0 Then fm$ = fm$ + "\strike" Else fm$ = fm$ + "\strike0"
            End If
            cst = st
            ci = 0
            v = Doc(k).co
            If v <> 0 Then
                For j = 1 To nco
                    If cols(j) = v Then ci = j: Exit For
                Next
            End If
            If ci <> cco Then fm$ = fm$ + "\cf" + NumS$(ci): cco = ci
            If fm$ <> "" Then o$ = o$ + fm$ + " ": needSp = 0
            c = Doc(k).c
            If c = 13 Then
                o$ = o$ + "\par"
            Else
                If needSp Then o$ = o$ + " ": needSp = 0
                Select Case c
                    Case 92: o$ = o$ + "\\"
                    Case 123: o$ = o$ + "\{"
                    Case 125: o$ = o$ + "\}"
                    Case 9: o$ = o$ + "\tab "
                    Case 1: o$ = o$ + PictRtf$(k)
                    Case Is >= 128: o$ = o$ + "\'" + LCase$(Hex$(c))
                    Case Else: o$ = o$ + Chr$(c)
                End Select
            End If
        Next
        Print #ff, o$
        ps = pe + 1
    Loop
    Print #ff, "}"
    Close #ff
End Sub

Sub LoadRTFText (s$)
    Dim stF(0 To 199) As Long, stFs(0 To 199) As Long, stSt(0 To 199) As Long, stCo(0 To 199) As Long
    Dim stSkip(0 To 199) As Long, stDest(0 To 199) As Long, stUc(0 To 199) As Long
    nC = 0
    nfm = 0: nct = 0
    rpF = 0: rpFs = 24: rpSt = 0: rpCo = 0: rpSkip = 0: rpDest = 0: rpUc = 1: rpSkipCh = 0: rpStar = 0
    rpAl = 0: rpLi = 0: rpRi = 0: rpFi = 0: rpBu = 0: rpDeff = 0: rpBin = 0
    rpFName$ = "": rpFNum = 0: rpR = -1: rpG = -1: rpB = -1
    rpTabs$ = "": appendTb = 0
    rpPictDepth = 0: rpDepthNow = 0: rpHex$ = "": rpRaw$ = ""
    depth = 0
    n = Len(s$): p = 1
    Do While p <= n
        ch = Asc(s$, p)
        Select Case ch
            Case 123
                If depth <= 199 Then
                    stF(depth) = rpF: stFs(depth) = rpFs: stSt(depth) = rpSt: stCo(depth) = rpCo
                    stSkip(depth) = rpSkip: stDest(depth) = rpDest: stUc(depth) = rpUc
                End If
                depth = depth + 1
                rpDepthNow = depth
                rpStar = 0
                p = p + 1
            Case 125
                If depth > 0 Then depth = depth - 1
                rpDepthNow = depth
                If depth <= 199 Then
                    rpF = stF(depth): rpFs = stFs(depth): rpSt = stSt(depth): rpCo = stCo(depth)
                    rpSkip = stSkip(depth): rpDest = stDest(depth): rpUc = stUc(depth)
                End If
                rpSkipCh = 0: rpStar = 0
                If rpPictDepth > 0 And depth < rpPictDepth Then
                    rpPictDepth = 0
                    RtfFinishPict
                End If
                p = p + 1
            Case 92
                p = p + 1
                If p > n Then Exit Do
                c2 = Asc(s$, p)
                If (c2 >= 65 And c2 <= 90) Or (c2 >= 97 And c2 <= 122) Then
                    q = p
                    Do While q <= n
                        c3 = Asc(s$, q)
                        If (c3 >= 65 And c3 <= 90) Or (c3 >= 97 And c3 <= 122) Then
                            q = q + 1
                        Else
                            Exit Do
                        End If
                    Loop
                    wd$ = Mid$(s$, p, q - p)
                    neg = 0: pv = 0: hasP = 0
                    If q <= n Then
                        If Asc(s$, q) = 45 Then neg = -1: q = q + 1
                    End If
                    Do While q <= n
                        c3 = Asc(s$, q)
                        If c3 >= 48 And c3 <= 57 Then
                            If pv < 10000000 Then pv = pv * 10 + (c3 - 48)
                            hasP = -1
                            q = q + 1
                        Else
                            Exit Do
                        End If
                    Loop
                    If neg Then pv = -pv
                    If q <= n Then
                        If Asc(s$, q) = 32 Then q = q + 1
                    End If
                    p = q
                    RtfWord wd$, pv, hasP
                    If rpBin > 0 Then
                        If rpDest = 3 Then rpRaw$ = rpRaw$ + Mid$(s$, p, rpBin)
                        p = p + rpBin: rpBin = 0
                    End If
                Else
                    Select Case c2
                        Case 39
                            hx$ = Mid$(s$, p + 1, 2)
                            p = p + 3
                            RtfEmit Val("&H" + hx$)
                        Case 92, 123, 125
                            RtfEmit c2
                            p = p + 1
                        Case 126
                            RtfEmit 160
                            p = p + 1
                        Case 95
                            RtfEmit 45
                            p = p + 1
                        Case 42
                            rpStar = -1
                            p = p + 1
                        Case 13, 10
                            RtfPar
                            p = p + 1
                        Case Else
                            p = p + 1
                    End Select
                End If
            Case 13, 10
                p = p + 1
            Case Else
                If rpDest = 3 And rpSkip = 0 Then
                    ' picture data: grab the whole run of hex digits at once
                    q = p
                    Do While q <= n
                        c3 = Asc(s$, q)
                        If (c3 >= 48 And c3 <= 57) Or (c3 >= 65 And c3 <= 70) Or (c3 >= 97 And c3 <= 102) Then q = q + 1 Else Exit Do
                    Loop
                    If q > p Then
                        rpHex$ = rpHex$ + Mid$(s$, p, q - p)
                        p = q
                    Else
                        p = p + 1
                    End If
                Else
                    RtfEmit ch
                    p = p + 1
                End If
        End Select
    Loop
    rpSkip = 0: rpDest = 0: rpSkipCh = 0
    If nC = 0 Then
        RtfPar
    ElseIf Doc(nC - 1).c <> 13 Then
        RtfPar
    End If
End Sub

Sub RtfWord (wd$, pv, hasP)
    If rpSkip Then rpStar = 0: Exit Sub
    If rpStar Then
        rpStar = 0
        If wd$ = "shppict" Then Exit Sub
        If wd$ = "pn" Then rpBu = -1
        rpSkip = -1
        Exit Sub
    End If
    If wd$ = "pict" And rpDest = 0 Then
        rpDest = 3: rpPictDepth = rpDepthNow
        rpPicType = 0: rpHex$ = "": rpRaw$ = ""
        rpPicW = 0: rpPicH = 0: rpPicGW = 0: rpPicGH = 0: rpPicSX = 100: rpPicSY = 100
        Exit Sub
    End If
    If rpDest = 3 Then
        Select Case wd$
            Case "pngblip": rpPicType = 1
            Case "jpegblip": rpPicType = 2
            Case "dibitmap": rpPicType = 3
            Case "wmetafile": rpPicType = 4
            Case "picw": rpPicW = pv
            Case "pich": rpPicH = pv
            Case "picwgoal": rpPicGW = pv
            Case "pichgoal": rpPicGH = pv
            Case "picscalex": rpPicSX = pv
            Case "picscaley": rpPicSY = pv
            Case "bin": rpBin = pv
        End Select
        Exit Sub
    End If
    If rpDest = 1 Then
        If wd$ = "f" Then rpFNum = pv: rpFName$ = ""
        Exit Sub
    End If
    If rpDest = 2 Then
        Select Case wd$
            Case "red": rpR = pv
            Case "green": rpG = pv
            Case "blue": rpB = pv
        End Select
        Exit Sub
    End If
    Select Case wd$
        Case "fonttbl": rpDest = 1
        Case "colortbl": rpDest = 2: rpR = -1: rpG = -1: rpB = -1
        Case "stylesheet", "info", "object", "header", "footer", "headerl", "headerr", "headerf", "footerl", "footerr", "footerf", "footnote"
            rpSkip = -1
        Case "pntext", "pntxta", "pntxtb", "fldinst", "listtable", "listoverridetable", "rsidtbl", "xmlnstbl", "listtext", "themedata"
            rpSkip = -1
        Case "colorschememapping", "latentstyles", "datastore", "mmathPr", "generator", "filetbl", "revtbl", "userprops", "nonshppict", "shp", "shpinst", "annotation", "atnid", "atnauthor"
            rpSkip = -1
        Case "pard": rpAl = 0: rpLi = 0: rpRi = 0: rpFi = 0: rpBu = 0: rpTabs$ = ""
        Case "tx"
            If pv > 0 And pv < 31680 Then rpTabs$ = TabAdd$(rpTabs$, pv)
        Case "plain": rpF = rpDeff: rpFs = 24: rpSt = 0: rpCo = 0
        Case "deff": rpDeff = pv: rpF = pv
        Case "f": rpF = pv
        Case "fs"
            If pv > 0 Then rpFs = pv
        Case "b"
            If hasP And pv = 0 Then rpSt = rpSt And Not 1 Else rpSt = rpSt Or 1
        Case "i"
            If hasP And pv = 0 Then rpSt = rpSt And Not 2 Else rpSt = rpSt Or 2
        Case "ul", "uld", "uldb", "ulw", "uldash", "ulth", "ulwave", "uldashd", "uldashdd", "ulhwave"
            If hasP And pv = 0 Then rpSt = rpSt And Not 4 Else rpSt = rpSt Or 4
        Case "ulnone": rpSt = rpSt And Not 4
        Case "strike"
            If hasP And pv = 0 Then rpSt = rpSt And Not 8 Else rpSt = rpSt Or 8
        Case "cf"
            If pv >= 0 And pv < nct Then rpCo = ctab(pv) Else rpCo = 0
        Case "ql", "qj": rpAl = 0
        Case "qc": rpAl = 1
        Case "qr": rpAl = 2
        Case "li": rpLi = pv
        Case "ri": rpRi = pv
        Case "fi": rpFi = pv
        Case "ls": rpBu = -1
        Case "par", "line", "sect", "row": RtfPar
        Case "tab", "cell": RtfEmit 9
        Case "uc": rpUc = pv
        Case "u"
            v = pv
            If v < 0 Then v = v + 65536
            RtfEmit UniToCp(v)
            rpSkipCh = rpUc
        Case "emdash": RtfEmit 151
        Case "endash": RtfEmit 150
        Case "bullet": RtfEmit 149
        Case "lquote": RtfEmit 145
        Case "rquote": RtfEmit 146
        Case "ldblquote": RtfEmit 147
        Case "rdblquote": RtfEmit 148
        Case "emspace", "enspace", "qmspace": RtfEmit 32
        Case "bin": rpBin = pv
    End Select
End Sub

Sub RtfEmit (c0)
    c = c0
    If rpSkip Then Exit Sub
    If rpDest = 3 Then Exit Sub
    If rpSkipCh > 0 Then rpSkipCh = rpSkipCh - 1: Exit Sub
    Select Case rpDest
        Case 1
            If c = 59 Then
                If nfm <= 299 Then
                    fmN(nfm) = rpFNum
                    fmFace(nfm) = MatchFace(LTrim$(RTrim$(rpFName$)))
                    nfm = nfm + 1
                End If
                rpFName$ = ""
            Else
                If Len(rpFName$) < 80 Then rpFName$ = rpFName$ + Chr$(c And 255)
            End If
        Case 2
            If c = 59 Then
                If nct <= 299 Then
                    If rpR < 0 And rpG < 0 And rpB < 0 Then
                        ctab(nct) = 0
                    Else
                        ctab(nct) = RgbV(MaxL(rpR, 0), MaxL(rpG, 0), MaxL(rpB, 0))
                    End If
                    nct = nct + 1
                End If
                rpR = -1: rpG = -1: rpB = -1
            End If
        Case Else
            If c < 32 And c <> 9 Then Exit Sub
            If c > 255 Then c = 63
            AppendRec c, RtfFace(rpF), rpFs, rpSt, rpCo, 0, 0, 0, 0, 0
    End Select
End Sub

Sub RtfPar
    If rpSkip <> 0 Or rpDest <> 0 Then Exit Sub
    appendTb = TabIntern(rpTabs$)
    AppendRec 13, RtfFace(rpF), rpFs, rpSt, rpCo, rpAl, rpLi, rpRi, rpFi, rpBu
    appendTb = 0
End Sub

Function RtfFace (num)
    RtfFace = defFace
    For i = 0 To nfm - 1
        If fmN(i) = num Then RtfFace = fmFace(i): Exit Function
    Next
End Function

'=====================================================================
'  FONTS AND TEXT LAYOUT
'=====================================================================
Function GetSlot (fa, hs, sy)
    Static lf, lh, ls, lr
    If lr > 0 Then
        If fa = lf And hs = lh And sy = ls Then GetSlot = lr: Exit Function
    End If
    r = 0
    For i = 1 To nSlot
        If Slot(i).face = fa And Slot(i).sz = hs And Slot(i).sty = sy Then r = i: Exit For
    Next
    If r = 0 Then
        If nSlot < MAXSLOT Then
            nSlot = nSlot + 1
            r = nSlot
            LoadSlot r, fa, hs, sy
        Else
            r = 1
        End If
    End If
    lf = fa: lh = hs: ls = sy: lr = r
    GetSlot = r
End Function

Sub LoadSlot (r, fa, hs, sy)
    fa2 = fa
    If fa2 < 1 Or fa2 > nFace Then fa2 = defFace
    px = Int(hs * 96 / 144 * 1.15 + 0.5)
    If px < 6 Then px = 6
    If px > 1200 Then px = 1200
    want = sy And 3
    Select Case want
        Case 3: order$ = "3120"
        Case 1: order$ = "10"
        Case 2: order$ = "20"
        Case Else: order$ = "0"
    End Select
    fn$ = "": got = 0
    For q = 1 To Len(order$)
        v = Val(Mid$(order$, q, 1))
        If faceFile$(fa2, v) <> "" Then fn$ = faceFile$(fa2, v): got = v: Exit For
    Next
    If fn$ = "" Then
        ' a family without a plain style: use whichever file it has
        For v = 0 To 3
            If faceFile$(fa2, v) <> "" Then fn$ = faceFile$(fa2, v): got = v: Exit For
        Next
    End If
    h = -1
    If fn$ <> "" Then
        quietErr = -1: errFlag = 0
        h = _LoadFont(fn$, px)
        If errFlag Then h = -1
        quietErr = 0
    End If
    If h <= 0 Then h = 16: got = 0
    Slot(r).face = fa: Slot(r).sz = hs: Slot(r).sty = sy
    Slot(r).hnd = h
    Slot(r).fh = _FontHeight(h)
    Slot(r).ac = Int(Slot(r).fh * 0.79 + 0.5)
    If (want And 1) <> 0 And (got And 1) = 0 Then Slot(r).fakeB = 1 + px \ 45 Else Slot(r).fakeB = 0
    For i = 0 To 255
        cwT(r, i) = -1
    Next
End Sub

Function SlotOf (k)
    SlotOf = GetSlot(Doc(k).f, Doc(k).sz * gScale, Doc(k).st And 3)
End Function

Function CharW (sl, code)
    w = cwT(sl, code)
    If w < 0 Then
        If code < 32 Then
            w = 0
        Else
            _Font Slot(sl).hnd, measImg
            w = _PrintWidth(Chr$(code), measImg) + Slot(sl).fakeB
        End If
        cwT(sl, code) = w
    End If
    CharW = w
End Function

Function TabW (x)
    For i = 1 To nCurTab
        If curTabPx(i) > x Then TabW = curTabPx(i) - x: Exit Function
    Next
    tsp = 48 * gScale
    w = tsp - (x Mod tsp)
    If w < 3 * gScale Then w = w + tsp
    TabW = w
End Function

Function WidthAt (k, x)
    cc = Doc(k).c
    If cc = 1 Then
        w = Doc(k).li * gScale \ 15
        If w < 1 Then w = 1
        WidthAt = w
    ElseIf cc = 9 Then
        WidthAt = TabW(x)
    ElseIf cc = 13 Then
        WidthAt = 0
    Else
        WidthAt = CharW(SlotOf(k), cc And 255)
    End If
End Function

Function WrapLimit
    If printMode Then WrapLimit = rulerWrap * gScale: Exit Function
    Select Case wrapMode
        Case 0
            WrapLimit = 1000000
        Case 1
            v = viewW - PADL - PADR
            If v < 40 Then v = 40
            WrapLimit = v
        Case Else
            WrapLimit = rulerWrap
    End Select
End Function

Function RulerWidth
    If wrapMode = 1 Then RulerWidth = WrapLimit Else RulerWidth = rulerWrap
End Function

Function ContentW
    If wrapMode = 0 Then
        v = docMaxW
        If v < rulerWrap Then v = rulerWrap
        ContentW = PADL + v + PADR + 40
    ElseIf wrapMode = 1 Then
        ContentW = viewW
    Else
        ContentW = PADL + rulerWrap + PADR
    End If
End Function

Sub DoLayout
    lim = WrapLimit
    aw = RulerWidth
    nL = 0: y = PADT: maxW = 0
    ps = 0
    Do While ps < nC
        pe = ps
        Do While Doc(pe).c <> 13
            pe = pe + 1
        Loop
        pli = Doc(pe).li * gScale \ 15: pri = Doc(pe).ri * gScale \ 15: pfi = Doc(pe).fi * gScale \ 15
        alg = Doc(pe).al: bul = Doc(pe).bu
        SetParaTabs Doc(pe).tb
        i = ps: first = -1
        Do
            bxp = -1
            If first Then
                sx = pli + pfi
                If bul Then
                    bxp = pli + pfi
                    If bxp < 0 Then bxp = 0
                    If pfi < 0 Then sx = pli Else sx = pli + pfi + 24 * gScale
                    If sx < bxp + 12 * gScale Then sx = bxp + 12 * gScale
                End If
            Else
                sx = pli
            End If
            If sx < 0 Then sx = 0
            rx = lim - pri
            If rx < sx + 24 * gScale Then rx = sx + 24 * gScale
            x = sx: brk = -1: j = i: le = -1
            Do
                cc = Doc(j).c
                If cc = 13 Then le = j + 1: Exit Do
                w = WidthAt(j, x)
                If cc = 1 And j > i Then brk = j
                If x + w > rx And j > i And cc <> 32 Then
                    If brk > i Then le = brk Else le = j
                    Exit Do
                End If
                x = x + w
                If cc = 32 Or cc = 9 Or cc = 45 Or cc = 1 Then brk = j + 1
                j = j + 1
            Loop
            ma = 0: md = 0: x = sx: lastX = sx
            For k = i To le - 1
                sl = SlotOf(k)
                cc = Doc(k).c
                If cc = 1 Then
                    pa = Doc(k).ri * gScale \ 15
                    If pa > ma Then ma = pa
                Else
                    If Slot(sl).ac > ma Then ma = Slot(sl).ac
                    If Slot(sl).fh - Slot(sl).ac > md Then md = Slot(sl).fh - Slot(sl).ac
                End If
                x = x + WidthAt(k, x)
                If cc <> 32 And cc <> 13 Then lastX = x
            Next
            lw = lastX - sx
            If wrapMode = 0 And printMode = 0 Then
                ar = aw - pri
                If ar < sx + 24 Then ar = sx + 24
            Else
                ar = rx
            End If
            fr = ar - sx - lw
            If fr < 0 Then fr = 0
            Select Case alg
                Case 1: x0 = sx + fr \ 2
                Case 2: x0 = sx + fr
                Case Else: x0 = sx
            End Select
            If nL > UBound(Ln) Then ReDim _Preserve Ln(0 To UBound(Ln) * 2 + 1) As LnT
            Ln(nL).s = i: Ln(nL).e = le: Ln(nL).y = y
            Ln(nL).h = ma + md: Ln(nL).ac = ma: Ln(nL).x0 = x0: Ln(nL).bx = bxp
            Ln(nL).w = x0 + lw: Ln(nL).tb = Doc(pe).tb
            If x0 + lw > maxW Then maxW = x0 + lw
            y = y + ma + md
            nL = nL + 1
            i = le
            first = 0
        Loop While i <= pe
        ps = pe + 1
    Loop
    docH = y + PADT
    docMaxW = maxW
    UpdateCaretPos
    needRender = -1
End Sub

Function LineOf (idx)
    lo = 0: hi = nL - 1
    Do While lo < hi
        md = (lo + hi + 1) \ 2
        If Ln(md).s <= idx Then lo = md Else hi = md - 1
    Loop
    LineOf = lo
End Function

Function LineAtY (y)
    If y < 0 Or nL < 1 Then LineAtY = 0: Exit Function
    lo = 0: hi = nL - 1
    Do While lo < hi
        md = (lo + hi + 1) \ 2
        If Ln(md).y <= y Then lo = md Else hi = md - 1
    Loop
    LineAtY = lo
End Function

Function XAt (L, idx)
    SetParaTabs Ln(L).tb
    x = Ln(L).x0
    For k = Ln(L).s To idx - 1
        x = x + WidthAt(k, x)
    Next
    XAt = x
End Function

Function IndexAtX (L, x)
    hitEOL = 0
    SetParaTabs Ln(L).tb
    xx = Ln(L).x0
    For k = Ln(L).s To Ln(L).e - 1
        cc = Doc(k).c
        If cc = 13 Then IndexAtX = k: Exit Function
        w = WidthAt(k, xx)
        If x < xx + w \ 2 Then IndexAtX = k: Exit Function
        xx = xx + w
    Next
    hitEOL = -1
    IndexAtX = Ln(L).e
End Function

Function HitTest (dx, dy)
    If nL = 0 Then HitTest = 0: hitEOL = 0: Exit Function
    L = LineAtY(dy)
    HitTest = IndexAtX(L, dx)
End Function

Sub UpdateCaretPos
    If nL = 0 Then Exit Sub
    If caret > nC - 1 Then caret = nC - 1
    L = LineOf(caret)
    If caretEOL <> 0 And L > 0 Then
        If Ln(L).s = caret Then
            If Doc(caret - 1).c <> 13 Then L = L - 1
        End If
    End If
    caretLine = L
    caretX = XAt(L, caret)
    If caret > Ln(L).s Then k = caret - 1 Else k = caret
    If k > nC - 1 Then k = nC - 1
    sl = SlotOf(k)
    caretY = Ln(L).y + Ln(L).ac - Slot(sl).ac
    caretH = Slot(sl).fh
End Sub

Sub EnsureCaretVisible
    If caretY < scrollY Then scrollY = caretY: needRender = -1
    If caretY + caretH > scrollY + viewH Then scrollY = caretY + caretH - viewH: needRender = -1
    px = PADL + caretX
    If px < scrollX + 4 Then scrollX = px - 60: needRender = -1
    If px > scrollX + viewW - 4 Then scrollX = px - viewW + 60: needRender = -1
    ClampScroll
End Sub

Sub ClampScroll
    m = docH - viewH
    If m < 0 Then m = 0
    If scrollY > m Then scrollY = m
    If scrollY < 0 Then scrollY = 0
    m = ContentW - viewW
    If m < 0 Then m = 0
    If scrollX > m Then scrollX = m
    If scrollX < 0 Then scrollX = 0
End Sub

'=====================================================================
'  DRAWING THE DOCUMENT
'=====================================================================
Sub RenderDoc
    If docImg = 0 Then Exit Sub
    _Dest docImg
    Line (0, 0)-(viewW - 1, viewH - 1), cWhite, BF
    If nL = 0 Then _Dest scrImg: Exit Sub
    ox = PADL - scrollX: oy = -scrollY
    s1 = MinL(caret, anchor): s2 = MaxL(caret, anchor)
    drawH = -1
    selPicK = -1
    For L = LineAtY(scrollY) To nL - 1
        ly = Ln(L).y + oy
        If ly >= viewH Then Exit For
        DrawTextLine docImg, Ln(L).s, Ln(L).e, Ln(L).ac, Ln(L).h, Ln(L).x0, Ln(L).bx, Ln(L).tb, ox, ly, s1, s2, viewW
    Next
    _Dest scrImg
End Sub

' Draws one laid-out line into img (used for the screen and for pages).
' s1..s2 is the selection range (pass -1,-1 for none).
Sub DrawTextLine (img, ls, le, lac, lh, lx0, lbx, ltb, ox, ly, s1, s2, maxX)
    Dim fc As _Unsigned Long, bc As _Unsigned Long
    SetParaTabs ltb
    _Dest img
    bl = ly + lac
    x = lx0
    If lbx >= 0 Then
        k = ls
        sl = SlotOf(k)
        rr = Slot(sl).ac \ 6
        If rr < 2 Then rr = 2
        cxp = ox + lbx + rr + 2 * gScale
        cyp = bl - Slot(sl).ac \ 3
        v = Doc(k).co
        bc = _RGB32((v \ 65536) And 255, (v \ 256) And 255, v And 255)
        For dyy = -rr To rr
            ddx = Int(Sqr(rr * rr - dyy * dyy) + 0.5)
            Line (cxp - ddx, cyp + dyy)-(cxp + ddx, cyp + dyy), bc
        Next
    End If
    For k = ls To le - 1
        cc = Doc(k).c
        sl = SlotOf(k)
        w = WidthAt(k, x)
        px = ox + x
        If px > maxX Then Exit For
        If k >= s1 And k < s2 Then
            ww = w
            If cc = 13 Then ww = 5
            If ww > 0 And cc <> 1 Then Line (px, ly)-(px + ww - 1, ly + lh - 1), cHi, BF
            fc = cWhite
        Else
            v = Doc(k).co
            fc = _RGB32((v \ 65536) And 255, (v \ 256) And 255, v And 255)
        End If
        If px + w >= 0 Then
            If cc = 1 Then
                ph = Doc(k).ri * gScale \ 15
                If ph < 1 Then ph = 1
                DrawPicture img, Doc(k).tb, px, bl - ph, w, ph
                If k >= s1 And k < s2 Then
                    If s2 - s1 = 1 And img = docImg Then
                        selPicK = k: selPicX = px: selPicY = bl - ph: selPicW = w: selPicH = ph
                        DrawPicHandles img, px, bl - ph, w, ph
                    Else
                        Line (px, bl - ph)-(px + w - 1, bl - 1), _RGBA32(10, 36, 106, 120), BF
                    End If
                End If
            End If
            If cc > 32 Then
                If Slot(sl).hnd <> drawH Then
                    drawH = Slot(sl).hnd
                    _Font drawH, img
                    _PrintMode _KeepBackground , img
                End If
                Color fc
                yy = bl - Slot(sl).ac
                _PrintString (px, yy), Chr$(cc)
                If Slot(sl).fakeB Then _PrintString (px + Slot(sl).fakeB, yy), Chr$(cc)
            End If
            stv = Doc(k).st
            If (stv And 12) <> 0 And cc <> 13 And cc <> 1 And w > 0 Then
                th = 1 + Slot(sl).fh \ 28
                If (stv And 4) <> 0 Then Line (px, bl + gScale)-(px + w - 1, bl + gScale + th - 1), fc, BF
                If (stv And 8) <> 0 Then
                    sy = bl - (Slot(sl).ac * 3) \ 10
                    Line (px, sy)-(px + w - 1, sy + th - 1), fc, BF
                End If
            End If
        End If
        x = x + w
    Next
End Sub

'=====================================================================
'  WINDOW LAYOUT AND CHROME
'=====================================================================
Sub ComputeUI
    menuH = uiFH + 7
    y = menuH
    If showTB Then tbY = y: tbH = 29: y = y + tbH
    If showFB Then fbY = y: fbH = 30: y = y + fbH
    If showRuler Then rulY = y: rulH = 28: y = y + rulH
    docY = y
    If showSB Then sbH = 20 Else sbH = 0
    sbY = scrH - sbH
    viewL = 2: viewT = docY + 2
    viewW = scrW - 4 - 16
    If viewW < 40 Then viewW = 40
    hasH = 0
    If ContentW > viewW Then hasH = -1
    viewH = sbY - docY - 4
    If hasH Then viewH = viewH - 16
    If viewH < 20 Then viewH = 20
    If docImg <> 0 Then
        If _Width(docImg) <> viewW Or _Height(docImg) <> viewH Then
            _FreeImage docImg
            docImg = 0
        End If
    End If
    If docImg = 0 Then
        docImg = _NewImage(viewW, viewH, 32)
        needRender = -1
    End If
    LayoutButtons
    ClampScroll
End Sub

Sub LayoutButtons
    nBtn = 0: nSep = 0
    If showTB Then
        x = 10: y = tbY + 4
        AddBtn x, y, 101, 1, "New"
        AddBtn x, y, 102, 2, "Open"
        AddBtn x, y, 103, 3, "Save"
        SepBtn x, y
        AddBtn x, y, 105, 4, "Print"
        AddBtn x, y, 106, 5, "Print Preview"
        SepBtn x, y
        AddBtn x, y, 208, 6, "Find"
        SepBtn x, y
        AddBtn x, y, 202, 7, "Cut"
        AddBtn x, y, 203, 8, "Copy"
        AddBtn x, y, 204, 9, "Paste"
        AddBtn x, y, 201, 10, "Undo"
        SepBtn x, y
        AddBtn x, y, 401, 11, "Date/Time"
    End If
    If showFB Then
        y = fbY + 4
        cbY = y
        cbFontX = 10: cbFontW = 160
        cbSizeX = cbFontX + cbFontW + 6: cbSizeW = 44
        cbScrX = cbSizeX + cbSizeW + 6: cbScrW = 120
        x = cbScrX + cbScrW + 6
        AddBtn x, y, 1001, 12, "Bold"
        AddBtn x, y, 1002, 13, "Italic"
        AddBtn x, y, 1003, 14, "Underline"
        AddBtn x, y, 1004, 15, "Color"
        SepBtn x, y
        AddBtn x, y, 1011, 16, "Align Left"
        AddBtn x, y, 1012, 17, "Center"
        AddBtn x, y, 1013, 18, "Align Right"
        SepBtn x, y
        AddBtn x, y, 1021, 19, "Bullets"
    Else
        cbY = -100
    End If
End Sub

Sub AddBtn (x, y, id, ic, tip$)
    If nBtn >= 40 Then Exit Sub
    nBtn = nBtn + 1
    bX(nBtn) = x: bY(nBtn) = y: bW(nBtn) = 23: bH(nBtn) = 22
    bId(nBtn) = id: bIcon(nBtn) = ic: bTip$(nBtn) = tip$
    x = x + 23
End Sub

Sub SepBtn (x, y)
    If nSep >= 20 Then Exit Sub
    nSep = nSep + 1
    sepX(nSep) = x + 3: sepY(nSep) = y
    x = x + 8
End Sub

Function BtnEnabled (id)
    If id >= 1000 Then BtnEnabled = -1 Else BtnEnabled = ItemEnabled(id)
End Function

Function BtnChecked (id, pe)
    v = 0
    Select Case id
        Case 1001: v = ((insSt And 1) <> 0)
        Case 1002: v = ((insSt And 2) <> 0)
        Case 1003: v = ((insSt And 4) <> 0)
        Case 1011: v = (Doc(pe).al = 0)
        Case 1012: v = (Doc(pe).al = 1)
        Case 1013: v = (Doc(pe).al = 2)
        Case 1021: v = (Doc(pe).bu <> 0)
    End Select
    BtnChecked = v
End Function

Function BtnHelp$ (id)
    Select Case id
        Case 1001: BtnHelp$ = "Makes the selection bold (toggle)."
        Case 1002: BtnHelp$ = "Makes the selection italic (toggle)."
        Case 1003: BtnHelp$ = "Underlines the selection (toggle)."
        Case 1004: BtnHelp$ = "Changes the color of the selection."
        Case 1011: BtnHelp$ = "Aligns text to the left."
        Case 1012: BtnHelp$ = "Centers text."
        Case 1013: BtnHelp$ = "Aligns text to the right."
        Case 1021: BtnHelp$ = "Inserts a bullet on this line."
        Case Else
            BtnHelp$ = ""
            For i = 1 To nMi
                If miId(i) = id Then BtnHelp$ = miHelp$(i): Exit Function
            Next
    End Select
End Function

Sub DrawAll
    _Dest scrImg
    Line (0, 0)-(scrW - 1, scrH - 1), cFace, BF
    hotM = 0
    If my >= 0 And my < menuH And mb1 = 0 Then hotM = MenuAt(mx)
    DrawMenuBar 0, hotM
    If showTB Then DrawBand tbY, tbH
    If showFB Then
        DrawBand fbY, fbH
        DrawCombo cbFontX, cbY, cbFontW, 21, faceName$(insF)
        DrawCombo cbSizeX, cbY, cbSizeW, 21, SizeText$(insSz)
        DrawCombo cbScrX, cbY, cbScrW, 21, "Western"
    End If
    pe = ParaEnd(caret)
    DrawButtons pe
    For s = 1 To nSep
        Line (sepX(s), sepY(s) + 1)-(sepX(s), sepY(s) + 20), cShadow
        Line (sepX(s) + 1, sepY(s) + 1)-(sepX(s) + 1, sepY(s) + 20), cWhite
    Next
    If showRuler Then DrawRuler pe
    DrawDocArea
    If showSB Then DrawStatus
    DrawTooltip
End Sub

Sub DrawBand (y, h)
    Line (0, y)-(scrW - 1, y), cShadow
    Line (0, y + 1)-(scrW - 1, y + 1), cWhite
    Bevel 3, y + 5, 5, y + h - 4, 3
End Sub

Sub DrawButtons (pe)
    For b = 1 To nBtn
        x = bX(b): y = bY(b): w = bW(b): h = bH(b)
        en = BtnEnabled(bId(b))
        ck = BtnChecked(bId(b), pe)
        hv = (b = hoverBtn)
        pr = 0
        If pressBtn = b And hv <> 0 And mb1 <> 0 Then pr = -1
        ofs = 0
        If ck Then
            _PutImage (x + 1, y + 1), dithB, scrImg, (0, 0)-(w - 3, h - 3)
            Bevel x, y, x + w - 1, y + h - 1, 4
            ofs = 1
        ElseIf pr Then
            Bevel x, y, x + w - 1, y + h - 1, 4
            ofs = 1
        ElseIf hv <> 0 And en <> 0 Then
            Bevel x, y, x + w - 1, y + h - 1, 3
        End If
        ix = x + (w - 16) \ 2 + ofs: iy = y + (h - 16) \ 2 + ofs
        ic = bIcon(b)
        If en Then
            _PutImage (ix, iy), iconImg(ic), scrImg
        Else
            _PutImage (ix, iy), iconDis(ic), scrImg
        End If
    Next
End Sub

Sub DrawCombo (x, y, w, h, t$)
    Bevel x, y, x + w - 1, y + h - 1, 2
    Line (x + 2, y + 2)-(x + w - 3, y + h - 3), cWhite, BF
    bx0 = x + w - 2 - 16
    Line (bx0, y + 2)-(x + w - 3, y + h - 3), cFace, BF
    Bevel bx0, y + 2, x + w - 3, y + h - 3, 1
    ArrowGlyph bx0 + 8, y + h \ 2, 2, cBlack
    s$ = t$
    Do While Len(s$) > 0 And TextW(s$) > bx0 - x - 6
        s$ = Left$(s$, Len(s$) - 1)
    Loop
    Txt x + 4, y + (h - uiFH) \ 2, s$, cBlack
End Sub

Sub DrawRuler (pe)
    y0 = rulY
    Line (0, y0)-(scrW - 1, y0 + rulH - 1), cFace, BF
    by1 = y0 + 5: by2 = y0 + 21
    bx1 = viewL: bx2 = viewL + viewW - 1
    zx = viewL + PADL - scrollX
    rw = RulerWidth
    wx1 = zx: wx2 = zx + rw
    If wx1 < bx1 + 1 Then wx1 = bx1 + 1
    If wx2 > bx2 - 1 Then wx2 = bx2 - 1
    If wx2 > wx1 Then Line (wx1, by1 + 1)-(wx2, by2 - 1), cWhite, BF
    Bevel bx1, by1, bx2, by2, 4
    If unitMode = 1 Then
        upx# = 96 / 2.54: subd = 4
    Else
        upx# = 96: subd = 8
    End If
    cy = (by1 + by2) \ 2
    t = 1
    Do
        xx = zx + Int(t * upx# / subd + 0.5)
        If xx > zx + rw Or xx > bx2 - 2 Then Exit Do
        If xx > bx1 + 1 Then
            If t Mod subd = 0 Then
                num$ = NumS$(t \ subd)
                tw = TextW(num$)
                Txt xx - tw \ 2, cy - uiFH \ 2, num$, cBlack
            ElseIf t Mod (subd \ 2) = 0 Then
                Line (xx, cy - 2)-(xx, cy + 2), cBlack
            Else
                PSet (xx, cy), cBlack
            End If
        End If
        t = t + 1
        If t > 4000 Then Exit Do
    Loop
    li = Doc(pe).li \ 15: ri = Doc(pe).ri \ 15: fi = Doc(pe).fi \ 15
    xF = zx + li + fi: xL = zx + li: xR = zx + rw - ri
    If xF >= bx1 And xF <= bx2 Then MarkerDown xF, by1
    If xL >= bx1 And xL <= bx2 Then MarkerUp xL, by2 - 5, -1
    If xR >= bx1 And xR <= bx2 Then MarkerUp xR, by2 - 5, 0
    tl$ = TabList$(Doc(pe).tb)
    For j = 1 To Len(tl$) \ 4
        tx = zx + CVL(Mid$(tl$, j * 4 - 3, 4)) \ 15
        If tx >= bx1 + 2 And tx <= bx2 - 6 Then
            Line (tx, by2 - 8)-(tx + 1, by2 - 2), cBlack, BF
            Line (tx, by2 - 3)-(tx + 5, by2 - 2), cBlack, BF
        End If
    Next
End Sub

Sub MarkerDown (x, y)
    For r = 0 To 4
        Line (x - 4 + r, y + r)-(x + 4 - r, y + r), cFace
    Next
    Line (x - 4, y)-(x + 4, y), cDark
    Line (x - 4, y)-(x, y + 4), cDark
    Line (x + 4, y)-(x, y + 4), cDark
End Sub

Sub MarkerUp (x, y, withBox)
    For r = 0 To 4
        Line (x - r, y + r)-(x + r, y + r), cFace
    Next
    Line (x, y)-(x - 4, y + 4), cDark
    Line (x, y)-(x + 4, y + 4), cDark
    Line (x - 4, y + 4)-(x + 4, y + 4), cDark
    If withBox Then
        Line (x - 4, y + 5)-(x + 4, y + 9), cFace, BF
        Line (x - 4, y + 5)-(x + 4, y + 9), cDark, B
    End If
End Sub

Sub DrawDocArea
    Bevel 0, docY, scrW - 1, sbY - 1, 2
    _PutImage (viewL, viewT), docImg, scrImg
    DrawVScroll viewL + viewW, viewT, viewH, scrollY, docH, viewH
    If hasH Then
        DrawHScroll viewL, viewT + viewH, viewW, scrollX, ContentW, viewW
        Line (viewL + viewW, viewT + viewH)-(viewL + viewW + 15, viewT + viewH + 15), cFace, BF
    End If
    If caret = anchor And _WindowHasFocus <> 0 Then
        If CaretOn Then
            cx0 = viewL + PADL - scrollX + caretX
            cy1 = viewT + caretY - scrollY: cy2 = cy1 + caretH - 1
            If cy1 < viewT Then cy1 = viewT
            If cy2 > viewT + viewH - 1 Then cy2 = viewT + viewH - 1
            If cx0 >= viewL And cx0 < viewL + viewW And cy2 >= cy1 Then Line (cx0, cy1)-(cx0, cy2), cBlack
        End If
    End If
End Sub

Function CaretOn
    t# = Timer(.001) - blinkT
    If t# < 0 Then
        blinkT = Timer(.001)
        t# = 0
    End If
    CaretOn = ((Int(t# / 0.53) Mod 2) = 0)
End Function

Sub DrawStatus
    y = sbY
    Line (0, y)-(scrW - 1, scrH - 1), cFace, BF
    m$ = statusMsg$
    If m$ = "" Then m$ = "For Help, press F1"
    Bevel 2, y + 2, scrW - 62, scrH - 2, 4
    Txt 6, y + (sbH - uiFH) \ 2 + 1, m$, cBlack
    Bevel scrW - 58, y + 2, scrW - 18, scrH - 2, 4
    For g = 0 To 2
        o = 4 + g * 4
        Line (scrW - 1 - o, scrH - 2)-(scrW - 2, scrH - 1 - o), cWhite
        Line (scrW - o, scrH - 2)-(scrW - 2, scrH - o), cShadow
        Line (scrW + 1 - o, scrH - 2)-(scrW - 2, scrH + 1 - o), cShadow
    Next
End Sub

Sub DrawTooltip
    If hoverBtn = 0 Or mb1 <> 0 Then Exit Sub
    If Timer(.001) - hoverT < 0.6 Then Exit Sub
    t$ = bTip$(hoverBtn)
    tw = TextW(t$) + 8: th = uiFH + 4
    x = mx: y = my + 20
    If x + tw > scrW Then x = scrW - tw
    If y + th > scrH Then y = my - th - 4
    Line (x, y)-(x + tw - 1, y + th - 1), cTip, BF
    Line (x, y)-(x + tw - 1, y + th - 1), cBlack, B
    Txt x + 4, y + 2, t$, cBlack
End Sub

'--- scrollbar drawing ----------------------------------------------
Sub DrawVScroll (x, y, h, sp, total, page)
    en = (total > page)
    tl = h - 32
    If tl > 0 Then
        hh = tl
        If hh > 2399 Then hh = 2399
        _PutImage (x, y + 16), dithV, scrImg, (0, 0)-(15, hh - 1)
    End If
    ScrollBtn x, y, 1, en
    ScrollBtn x, y + h - 16, 2, en
    If en <> 0 And tl >= 8 Then
        ThumbGeom tl, sp, total, page, tp, tlen
        Line (x, y + 16 + tp)-(x + 15, y + 16 + tp + tlen - 1), cFace, BF
        Bevel x, y + 16 + tp, x + 15, y + 16 + tp + tlen - 1, 1
    End If
End Sub

Sub DrawHScroll (x, y, w, sp, total, page)
    en = (total > page)
    tl = w - 32
    If tl > 0 Then
        ww = tl
        If ww > 2999 Then ww = 2999
        _PutImage (x + 16, y), dithH, scrImg, (0, 0)-(ww - 1, 15)
    End If
    ScrollBtn x, y, 3, en
    ScrollBtn x + w - 16, y, 4, en
    If en <> 0 And tl >= 8 Then
        ThumbGeom tl, sp, total, page, tp, tlen
        Line (x + 16 + tp, y)-(x + 16 + tp + tlen - 1, y + 15), cFace, BF
        Bevel x + 16 + tp, y, x + 16 + tp + tlen - 1, y + 15, 1
    End If
End Sub

Sub ScrollBtn (x, y, dirn, en)
    Line (x, y)-(x + 15, y + 15), cFace, BF
    Bevel x, y, x + 15, y + 15, 1
    If en Then
        ArrowGlyph x + 7, y + 7, dirn, cBlack
    Else
        ArrowGlyph x + 8, y + 8, dirn, cWhite
        ArrowGlyph x + 7, y + 7, dirn, cShadow
    End If
End Sub

Sub ArrowGlyph (cx, cy, dirn, col As _Unsigned Long)
    Select Case dirn
        Case 1
            For r = 0 To 3: Line (cx - r, cy - 2 + r)-(cx + r, cy - 2 + r), col: Next
        Case 2
            For r = 0 To 3: Line (cx - 3 + r, cy - 1 + r)-(cx + 3 - r, cy - 1 + r), col: Next
        Case 3
            For r = 0 To 3: Line (cx - 2 + r, cy - r)-(cx - 2 + r, cy + r), col: Next
        Case 4
            For r = 0 To 3: Line (cx - 1 + r, cy - 3 + r)-(cx - 1 + r, cy + 3 - r), col: Next
    End Select
End Sub

'--- basic drawing helpers ------------------------------------------
Sub Bevel (x1, y1, x2, y2, kind)
    Select Case kind
        Case 1
            Line (x1, y1)-(x2 - 1, y1), cFace
            Line (x1, y1)-(x1, y2 - 1), cFace
            Line (x1 + 1, y1 + 1)-(x2 - 2, y1 + 1), cWhite
            Line (x1 + 1, y1 + 1)-(x1 + 1, y2 - 2), cWhite
            Line (x1, y2)-(x2, y2), cDark
            Line (x2, y1)-(x2, y2), cDark
            Line (x1 + 1, y2 - 1)-(x2 - 1, y2 - 1), cShadow
            Line (x2 - 1, y1 + 1)-(x2 - 1, y2 - 1), cShadow
        Case 2
            Line (x1, y1)-(x2 - 1, y1), cShadow
            Line (x1, y1)-(x1, y2 - 1), cShadow
            Line (x1 + 1, y1 + 1)-(x2 - 2, y1 + 1), cDark
            Line (x1 + 1, y1 + 1)-(x1 + 1, y2 - 2), cDark
            Line (x1, y2)-(x2, y2), cWhite
            Line (x2, y1)-(x2, y2), cWhite
            Line (x1 + 1, y2 - 1)-(x2 - 1, y2 - 1), cFace
            Line (x2 - 1, y1 + 1)-(x2 - 1, y2 - 1), cFace
        Case 3
            Line (x1, y1)-(x2 - 1, y1), cWhite
            Line (x1, y1)-(x1, y2 - 1), cWhite
            Line (x1, y2)-(x2, y2), cShadow
            Line (x2, y1)-(x2, y2), cShadow
        Case 4
            Line (x1, y1)-(x2 - 1, y1), cShadow
            Line (x1, y1)-(x1, y2 - 1), cShadow
            Line (x1, y2)-(x2, y2), cWhite
            Line (x2, y1)-(x2, y2), cWhite
    End Select
End Sub

Sub Txt (x, y, s$, c As _Unsigned Long)
    If s$ = "" Then Exit Sub
    Color c
    _PrintString (x, y), s$
End Sub

Sub TxtMn (x, y, s$, c As _Unsigned Long)
    p = InStr(s$, "&")
    If p = 0 Then Txt x, y, s$, c: Exit Sub
    t$ = Left$(s$, p - 1) + Mid$(s$, p + 1)
    Txt x, y, t$, c
    ux = x + TextW(Left$(s$, p - 1))
    uw = TextW(Mid$(s$, p + 1, 1))
    If uw > 0 Then Line (ux, y + uiFH - 2)-(ux + uw - 1, y + uiFH - 2), c
End Sub

Sub CheckGlyph (x, y, c As _Unsigned Long)
    Line (x, y - 1)-(x + 2, y + 1), c
    Line (x + 2, y + 1)-(x + 6, y - 3), c
    Line (x, y)-(x + 2, y + 2), c
    Line (x + 2, y + 2)-(x + 6, y - 2), c
    Line (x, y + 1)-(x + 2, y + 3), c
    Line (x + 2, y + 3)-(x + 6, y - 1), c
End Sub

Sub FocusRect (x1, y1, x2, y2)
    For xx = x1 To x2 Step 2
        PSet (xx, y1), cBlack: PSet (xx, y2), cBlack
    Next
    For yy = y1 To y2 Step 2
        PSet (x1, yy), cBlack: PSet (x2, yy), cBlack
    Next
End Sub

Function TextW (s$)
    If s$ = "" Then TextW = 0 Else TextW = _PrintWidth(s$, scrImg)
End Function

'=====================================================================
'  MENUS
'=====================================================================
Sub DrawMenuBar (openM, hotM)
    Line (0, 0)-(scrW - 1, menuH - 1), cFace, BF
    For m = 1 To nMenu
        x = menuX(m): w = menuW(m): ofs = 0
        If m = openM Then
            Bevel x, 1, x + w - 1, menuH - 2, 4
            ofs = 1
        ElseIf m = hotM Then
            Bevel x, 1, x + w - 1, menuH - 2, 3
        End If
        TxtMn x + 7 + ofs, (menuH - uiFH) \ 2 + ofs, mTitle$(m), cBlack
    Next
End Sub

Function MenuAt (x)
    MenuAt = 0
    For m = 1 To nMenu
        If x >= menuX(m) And x < menuX(m) + menuW(m) Then MenuAt = m: Exit Function
    Next
End Function

Function ItemHt (i)
    If miLabel$(i) = "-" Then ItemHt = 9 Else ItemHt = uiFH + 5
End Function

Function ItemVisible (i)
    id = miId(i)
    ItemVisible = -1
    If id = 110 Then
        If recent$(1) = "" Then ItemVisible = 0
    ElseIf id >= 111 And id <= 114 Then
        If recent$(id - 110) = "" Then ItemVisible = 0
    End If
End Function

Function ItemLabel$ (i)
    id = miId(i)
    If id >= 111 And id <= 114 Then
        ItemLabel$ = "&" + NumS$(id - 110) + " " + ShortPath$(recent$(id - 110))
    Else
        ItemLabel$ = miLabel$(i)
    End If
End Function

Function ItemEnabled (id)
    Select Case id
        Case 108, 205, 211, 213, 402, 601, 702, 703
            ItemEnabled = 0
        Case 201: ItemEnabled = (nUndo > 0)
        Case 202, 203, 206: ItemEnabled = (caret <> anchor)
        Case 204: ItemEnabled = (clipHas <> 0 Or clipRich$ <> "")
        Case 212: ItemEnabled = (SelPic >= 0)
        Case 701: ItemEnabled = isMax
        Case 705: ItemEnabled = (isMax = 0)
        Case Else: ItemEnabled = -1
    End Select
End Function

Function ItemChecked (id)
    Select Case id
        Case 301: ItemChecked = showTB
        Case 302: ItemChecked = showFB
        Case 303: ItemChecked = showRuler
        Case 304: ItemChecked = showSB
        Case 502: ItemChecked = (Doc(ParaEnd(caret)).bu <> 0)
        Case Else: ItemChecked = 0
    End Select
End Function

Sub MenuGeom (m, gx, gy, gw, gh)
    If m >= 8 Then
        gx = ctxX: gy = ctxY
    Else
        gx = menuX(m): gy = menuH - 1
    End If
    wl = 0: wk = 0: gh = 6
    For i = 1 To nMi
        If miMenu(i) = m Then
            If ItemVisible(i) Then
                gh = gh + ItemHt(i)
                If miLabel$(i) <> "-" Then
                    t = TextW(StripAmp$(ItemLabel$(i)))
                    If t > wl Then wl = t
                    t = TextW(miKey$(i))
                    If t > wk Then wk = t
                End If
            End If
        End If
    Next
    gw = 22 + wl + 18 + wk + 18
    If gw < 120 Then gw = 120
    If gx + gw > scrW Then gx = scrW - gw
    If gy + gh > scrH Then gy = scrH - gh
    If gx < 0 Then gx = 0
    If gy < 0 Then gy = 0
End Sub

Function NextItem (m, cur, d)
    Dim lst(1 To 90) As Long
    n = 0: pos0 = 0
    For i = 1 To nMi
        If miMenu(i) = m Then
            If ItemVisible(i) And miLabel$(i) <> "-" Then
                n = n + 1: lst(n) = i
                If i = cur Then pos0 = n
            End If
        End If
    Next
    If n = 0 Then NextItem = 0: Exit Function
    If pos0 = 0 Then
        If d > 0 Then NextItem = lst(1) Else NextItem = lst(n)
    Else
        p = pos0 + d
        If p > n Then p = 1
        If p < 1 Then p = n
        NextItem = lst(p)
    End If
End Function

Function MenuByMnemonic (L)
    MenuByMnemonic = 0
    For m = 1 To nMenu
        p = InStr(mTitle$(m), "&")
        If p > 0 Then
            If UCase$(Mid$(mTitle$(m), p + 1, 1)) = Chr$(L) Then MenuByMnemonic = m: Exit Function
        End If
    Next
End Function

Function ItemByMnemonic (m, L)
    ItemByMnemonic = 0
    For i = 1 To nMi
        If miMenu(i) = m Then
            If ItemVisible(i) Then
                lab$ = ItemLabel$(i)
                p = InStr(lab$, "&")
                If p > 0 Then
                    If UCase$(Mid$(lab$, p + 1, 1)) = Chr$(L) Then ItemByMnemonic = i: Exit Function
                End If
            End If
        End If
    Next
End Function

Function RunMenu (startM, byKey)
    bg = _CopyImage(scrImg)
    m = startM: hi = 0
    If byKey Then hi = NextItem(m, 0, 1)
    res = 0: done = 0
    lmx = mx: lmy = my
    Do
        _Limit 60
        PollMouse
        MenuGeom m, gx, gy, gw, gh
        overItem = 0
        If mx >= gx And mx < gx + gw And my >= gy And my < gy + gh Then
            iy = gy + 3
            For i = 1 To nMi
                If miMenu(i) = m Then
                    If ItemVisible(i) Then
                        ih = ItemHt(i)
                        If my >= iy And my < iy + ih Then overItem = i
                        iy = iy + ih
                    End If
                End If
            Next
        End If
        overBar = 0
        If m < 8 And my >= 0 And my < menuH Then overBar = MenuAt(mx)
        If overBar > 0 And overBar <> m Then m = overBar: hi = 0
        If mx <> lmx Or my <> lmy Then
            If overItem > 0 Then
                If miLabel$(overItem) <> "-" Then hi = overItem
            End If
            lmx = mx: lmy = my
        End If
        If mRel <> 0 And overItem > 0 Then
            If miLabel$(overItem) <> "-" Then
                If ItemEnabled(miId(overItem)) Then res = miId(overItem): done = -1
            End If
        End If
        If mPress <> 0 And done = 0 Then
            If overItem = 0 And overBar = 0 Then done = -1
            If overBar > 0 And overBar = m Then done = -1
        End If
        k = _KeyHit
        Do While k <> 0 And done = 0
            If k > 0 And k < 100000 Then
                Select Case k
                    Case 27
                        done = -1
                    Case 19200
                        If m < 8 Then
                            m = m - 1
                            If m < 1 Then m = nMenu
                            hi = NextItem(m, 0, 1)
                        End If
                    Case 19712
                        If m < 8 Then
                            m = m + 1
                            If m > nMenu Then m = 1
                            hi = NextItem(m, 0, 1)
                        End If
                    Case 18432
                        hi = NextItem(m, hi, -1)
                    Case 20480
                        hi = NextItem(m, hi, 1)
                    Case 13, 32
                        If hi > 0 Then
                            If ItemEnabled(miId(hi)) Then res = miId(hi): done = -1
                        End If
                    Case Else
                        L = AltLetter(k)
                        If L > 0 Then
                            it = ItemByMnemonic(m, L)
                            If it > 0 Then
                                If ItemEnabled(miId(it)) Then res = miId(it): done = -1
                            End If
                        End If
                End Select
            End If
            If done = 0 Then k = _KeyHit
        Loop
        If done = 0 Then
            _PutImage (0, 0), bg, scrImg
            If m < 8 Then DrawMenuBar m, 0
            DrawDropdown m, hi
            If hi > 0 Then statusMsg$ = miHelp$(hi) Else statusMsg$ = ""
            If showSB Then DrawStatus
            Present
        End If
    Loop Until done
    _PutImage (0, 0), bg, scrImg
    _FreeImage bg
    statusMsg$ = ""
    RunMenu = res
End Function

Sub DrawDropdown (m, hi)
    Dim tc As _Unsigned Long
    MenuGeom m, gx, gy, gw, gh
    Line (gx, gy)-(gx + gw - 1, gy + gh - 1), cFace, BF
    Bevel gx, gy, gx + gw - 1, gy + gh - 1, 1
    iy = gy + 3
    For i = 1 To nMi
        If miMenu(i) = m Then
            If ItemVisible(i) Then
                ih = ItemHt(i)
                If miLabel$(i) = "-" Then
                    Line (gx + 3, iy + 3)-(gx + gw - 4, iy + 3), cShadow
                    Line (gx + 3, iy + 4)-(gx + gw - 4, iy + 4), cWhite
                Else
                    en = ItemEnabled(miId(i))
                    lab$ = ItemLabel$(i)
                    ty = iy + (ih - uiFH) \ 2
                    kx = gx + gw - 14 - TextW(miKey$(i))
                    ck = ItemChecked(miId(i))
                    If i = hi Then
                        Line (gx + 3, iy)-(gx + gw - 4, iy + ih - 1), cHi, BF
                        If en Then tc = cWhite Else tc = cShadow
                        TxtMn gx + 20, ty, lab$, tc
                        Txt kx, ty, miKey$(i), tc
                        If ck Then CheckGlyph gx + 7, iy + ih \ 2, tc
                    ElseIf en Then
                        TxtMn gx + 20, ty, lab$, cBlack
                        Txt kx, ty, miKey$(i), cBlack
                        If ck Then CheckGlyph gx + 7, iy + ih \ 2, cBlack
                    Else
                        TxtMn gx + 21, ty + 1, lab$, cWhite
                        TxtMn gx + 20, ty, lab$, cShadow
                        Txt kx + 1, ty + 1, miKey$(i), cWhite
                        Txt kx, ty, miKey$(i), cShadow
                    End If
                End If
                iy = iy + ih
            End If
        End If
    Next
End Sub

'=====================================================================
'  DROP-DOWN LIST (combo boxes, colour picker)
'=====================================================================
Function PopupList (px0, py0, pw0, n, sel, style)
    PopupList = -1
    If n <= 0 Then Exit Function
    Dim tcol As _Unsigned Long
    ih = uiFH + 3
    vis = n
    If vis > 12 Then vis = 12
    x0 = px0: y0 = py0: pw = pw0
    ph = vis * ih + 2
    If y0 + ph > scrH Then y0 = py0 - ph - 22
    If y0 < 0 Then y0 = 0
    If x0 + pw > scrW Then x0 = scrW - pw
    If x0 < 0 Then x0 = 0
    hi = sel
    If hi < 0 Or hi > n - 1 Then hi = 0
    top = hi - vis \ 2
    If top > n - vis Then top = n - vis
    If top < 0 Then top = 0
    sb = 0
    If n > vis Then sb = 16
    bg = _CopyImage(scrImg)
    res = -1: done = 0
    lmx = mx: lmy = my
    Do
        _Limit 60
        PollMouse
        inList = (mx >= x0 And mx < x0 + pw And my >= y0 And my < y0 + ph)
        inItems = (inList <> 0 And mx < x0 + pw - 1 - sb)
        If inItems <> 0 And (mx <> lmx Or my <> lmy) Then
            it = top + (my - y0 - 1) \ ih
            If it >= 0 And it < n Then hi = it
        End If
        lmx = mx: lmy = my
        If mWheel <> 0 Then top = top + mWheel * 3
        If mRel <> 0 And inItems <> 0 Then
            it = top + (my - y0 - 1) \ ih
            If it >= 0 And it < n Then res = it: done = -1
        End If
        If mPress <> 0 And done = 0 Then
            If inList = 0 Then
                done = -1
            ElseIf sb > 0 And mx >= x0 + pw - 1 - sb Then
                rel = my - y0 - 1
                If rel < 16 Then
                    top = top - 1
                ElseIf rel >= ph - 2 - 16 Then
                    top = top + 1
                Else
                    If ph - 2 - 32 > 0 Then top = (rel - 16) * n \ (ph - 2 - 32) - vis \ 2
                End If
            End If
        End If
        k = _KeyHit
        Do While k <> 0 And done = 0
            If k > 0 Then
                Select Case k
                    Case 27: done = -1
                    Case 13: res = hi: done = -1
                    Case 18432: hi = hi - 1
                    Case 20480: hi = hi + 1
                    Case 18688: hi = hi - vis
                    Case 20736: hi = hi + vis
                    Case 18176: hi = 0
                    Case 20224: hi = n - 1
                    Case 33 To 126
                        ' jump to the next item starting with that letter
                        c$ = UCase$(Chr$(k))
                        For j = 1 To n
                            jj = (hi + j) Mod n
                            If UCase$(Left$(LTrim$(popItem$(jj)), 1)) = c$ Then hi = jj: Exit For
                        Next
                End Select
                If hi < 0 Then hi = 0
                If hi > n - 1 Then hi = n - 1
                If hi < top Then top = hi
                If hi >= top + vis Then top = hi - vis + 1
            End If
            If done = 0 Then k = _KeyHit
        Loop
        If top > n - vis Then top = n - vis
        If top < 0 Then top = 0
        If done = 0 Then
            _PutImage (0, 0), bg, scrImg
            Line (x0, y0)-(x0 + pw - 1, y0 + ph - 1), cBlack, B
            Line (x0 + 1, y0 + 1)-(x0 + pw - 2, y0 + ph - 2), cWhite, BF
            For r = 0 To vis - 1
                it = top + r
                If it < n Then
                    iy = y0 + 1 + r * ih
                    tcol = cBlack
                    If it = hi Then
                        Line (x0 + 1, iy)-(x0 + pw - 2 - sb, iy + ih - 1), cHi, BF
                        tcol = cWhite
                    End If
                    If style = 1 Then
                        v = popCol(it)
                        Line (x0 + 4, iy + 2)-(x0 + 24, iy + ih - 3), _RGB32((v \ 65536) And 255, (v \ 256) And 255, v And 255), BF
                        Line (x0 + 4, iy + 2)-(x0 + 24, iy + ih - 3), cBlack, B
                        Txt x0 + 30, iy + 1, popItem$(it), tcol
                    Else
                        Txt x0 + 4, iy + 1, popItem$(it), tcol
                    End If
                End If
            Next
            If sb > 0 Then DrawVScroll x0 + pw - 1 - sb, y0 + 1, ph - 2, top * ih, n * ih, vis * ih
            Present
        End If
    Loop Until done
    _PutImage (0, 0), bg, scrImg
    _FreeImage bg
    PopupList = res
End Function

'=====================================================================
'  DIALOG FRAMEWORK
'  kinds: 1 label 2 button 3 edit 4 check 5 radio 6 list 7 group
'         8 drop-down list 9 custom drawing
'  DlgRun returns a button id, or 1000 + control index on a change.
'=====================================================================
Sub DlgBegin (title$, w, h)
    dlgTitle$ = title$: dlgW = w: dlgH = h
    dlgX = (scrW - w) \ 2: dlgY = (scrH - h) \ 2
    If dlgX < 0 Then dlgX = 0
    If dlgY < 0 Then dlgY = 0
    nCtl = 0: dlgFocus = 0: dlgPress = 0: dlgDrag = 0: dlgDbl = 0
    If needRender Then RenderDoc: needRender = 0
    DrawAll
    If dlgBg <> 0 Then _FreeImage dlgBg
    dlgBg = _CopyImage(scrImg)
    If curCursor Then
        _MouseShow "DEFAULT"
        curCursor = 0
    End If
    statusMsg$ = ""
End Sub

Sub DlgEnd
    If dlgBg <> 0 Then _FreeImage dlgBg
    dlgBg = 0
    needRender = -1
End Sub

Function AddCtl (kind, x, y, w, h, t$, id)
    If nCtl >= MAXCTL Then AddCtl = MAXCTL: Exit Function
    nCtl = nCtl + 1: i = nCtl
    dk(i) = kind: dx1(i) = x: dy1(i) = y: dw(i) = w: dh(i) = h
    dt$(i) = t$: did(i) = id: dv(i) = 0: dg(i) = 0: den(i) = -1
    dtop(i) = 0: dcar(i) = Len(t$): dall(i) = -1: ddef(i) = 0: dn(i) = 0
    If dlgFocus = 0 And Focusable(i) <> 0 Then dlgFocus = i
    AddCtl = i
End Function

Function Focusable (i)
    k = dk(i)
    Focusable = 0
    If den(i) = 0 Then Exit Function
    If k = 2 Or k = 3 Or k = 4 Or k = 5 Or k = 6 Or k = 8 Then Focusable = -1
End Function

Function InCtl (i, ox, oy)
    InCtl = (mx >= ox + dx1(i) And mx < ox + dx1(i) + dw(i) And my >= oy + dy1(i) And my < oy + dy1(i) + dh(i))
End Function

Sub MoveFocus (d)
    If nCtl = 0 Then Exit Sub
    i = dlgFocus
    For t = 1 To nCtl
        i = i + d
        If i > nCtl Then i = 1
        If i < 1 Then i = nCtl
        If Focusable(i) Then dlgFocus = i: Exit Sub
    Next
End Sub

Sub SetRadio (i)
    For j = 1 To nCtl
        If dk(j) = 5 And dg(j) = dg(i) Then dv(j) = 0
    Next
    dv(i) = 1
End Sub

Sub ListEnsure (i)
    vis = (dh(i) - 4) \ (uiFH + 2)
    If vis < 1 Then vis = 1
    If dv(i) < dtop(i) Then dtop(i) = dv(i)
    If dv(i) >= dtop(i) + vis Then dtop(i) = dv(i) - vis + 1
    ListClamp i
End Sub

Sub ListClamp (i)
    vis = (dh(i) - 4) \ (uiFH + 2)
    If dtop(i) > dn(i) - vis Then dtop(i) = dn(i) - vis
    If dtop(i) < 0 Then dtop(i) = 0
End Sub

Function DlgRun
    res = 0
    Do
        _Limit 60
        ex = _Exit
        If ex <> 0 Then exitPending = -1: res = 2
        PollMouse
        ox = dlgX + 4: oy = dlgY + 25
        k = _KeyHit
        Do While k <> 0 And res = 0
            If k > 0 Then res = DlgKey(k)
            If res = 0 Then k = _KeyHit
        Loop
        If res = 0 Then res = DlgMouse(ox, oy)
        DlgDraw
        Present
    Loop While res = 0
    DlgRun = res
End Function

Function DlgKey (k)
    DlgKey = 0
    dlgDbl = 0
    If k >= 100000 Then Exit Function
    shift = _KeyDown(100303) Or _KeyDown(100304)
    ctrl = _KeyDown(100305) Or _KeyDown(100306)
    alt = _KeyDown(100307) Or _KeyDown(100308)
    blinkT = Timer(.001)
    If k = 3840 Then k = 9: shift = -1
    If k = 27 Then DlgKey = 2: Exit Function
    If k = 9 And ctrl = 0 Then
        If shift Then MoveFocus -1 Else MoveFocus 1
        If dlgFocus > 0 Then
            If dk(dlgFocus) = 3 Then dall(dlgFocus) = -1: dcar(dlgFocus) = Len(dt$(dlgFocus))
        End If
        Exit Function
    End If
    f = dlgFocus
    If k = 13 Then
        If f > 0 Then
            If dk(f) = 2 And den(f) <> 0 Then DlgKey = did(f): Exit Function
        End If
        For i = 1 To nCtl
            If dk(i) = 2 And ddef(i) <> 0 And den(i) <> 0 Then DlgKey = did(i): Exit Function
        Next
        Exit Function
    End If
    If alt <> 0 And ctrl = 0 Then
        L = AltLetter(k)
        If L > 0 Then DlgKey = DlgMnemonic(L)
        Exit Function
    End If
    If f = 0 Then Exit Function
    Select Case dk(f)
        Case 3
            s$ = dt$(f): cp = dcar(f)
            If cp > Len(s$) Then cp = Len(s$)
            chg = 0
            If ctrl <> 0 And alt = 0 Then
                If k = 22 Or k = 86 Or k = 118 Then
                    t$ = CleanText$(ClipText$)
                    q = InStr(t$, Chr$(13))
                    If q > 0 Then t$ = Left$(t$, q - 1)
                    If dall(f) Then s$ = "": cp = 0
                    s$ = Left$(s$, cp) + t$ + Mid$(s$, cp + 1)
                    cp = cp + Len(t$): chg = -1
                ElseIf k = 1 Or k = 65 Or k = 97 Then
                    dall(f) = -1: cp = Len(s$)
                End If
            Else
                Select Case k
                    Case 8
                        If dall(f) Then
                            s$ = "": cp = 0: chg = -1
                        ElseIf cp > 0 Then
                            s$ = Left$(s$, cp - 1) + Mid$(s$, cp + 1): cp = cp - 1: chg = -1
                        End If
                    Case 21248
                        If dall(f) Then
                            s$ = "": cp = 0: chg = -1
                        ElseIf cp < Len(s$) Then
                            s$ = Left$(s$, cp) + Mid$(s$, cp + 2): chg = -1
                        End If
                    Case 19200
                        If cp > 0 Then cp = cp - 1
                        dall(f) = 0
                    Case 19712
                        If cp < Len(s$) Then cp = cp + 1
                        dall(f) = 0
                    Case 18176
                        cp = 0: dall(f) = 0
                    Case 20224
                        cp = Len(s$): dall(f) = 0
                    Case Else
                        c = MapTyped(k)
                        If c >= 32 Then
                            If dall(f) Then s$ = "": cp = 0
                            If Len(s$) < 250 Then
                                s$ = Left$(s$, cp) + Chr$(c) + Mid$(s$, cp + 1)
                                cp = cp + 1: chg = -1
                            End If
                        End If
                End Select
            End If
            dt$(f) = s$: dcar(f) = cp
            If chg Then dall(f) = 0: DlgKey = 1000 + f
        Case 6
            n = dn(f)
            If n = 0 Then Exit Function
            v = dv(f)
            vis = (dh(f) - 4) \ (uiFH + 2)
            Select Case k
                Case 18432: v = v - 1
                Case 20480: v = v + 1
                Case 18688: v = v - vis
                Case 20736: v = v + vis
                Case 18176: v = 0
                Case 20224: v = n - 1
                Case Else
                    c = UpLetter(k)
                    If c > 0 Then
                        For j = 1 To n
                            q = (v + j) Mod n
                            If UCase$(Left$(dl$(f, q), 1)) = Chr$(c) Then v = q: Exit For
                        Next
                    End If
            End Select
            If v < 0 Then v = 0
            If v > n - 1 Then v = n - 1
            If v <> dv(f) Then
                dv(f) = v
                ListEnsure f
                DlgKey = 1000 + f
            End If
        Case 4
            If k = 32 Then dv(f) = 1 - dv(f): DlgKey = 1000 + f
        Case 5
            If k = 32 Then SetRadio f: DlgKey = 1000 + f
            If k = 20480 Or k = 19712 Or k = 18432 Or k = 19200 Then
                d = 1
                If k = 18432 Or k = 19200 Then d = -1
                j = f
                Do
                    j = j + d
                    If j < 1 Or j > nCtl Then Exit Do
                    If dk(j) = 5 And dg(j) = dg(f) Then
                        SetRadio j
                        dlgFocus = j
                        DlgKey = 1000 + j
                        Exit Do
                    End If
                Loop
            End If
        Case 2
            If k = 32 Then DlgKey = did(f)
        Case 8
            n = dn(f): v = dv(f)
            If k = 18432 Or k = 19200 Then v = v - 1
            If k = 20480 Or k = 19712 Then v = v + 1
            If v < 0 Then v = 0
            If v > n - 1 Then v = n - 1
            If v <> dv(f) Then dv(f) = v: DlgKey = 1000 + f
    End Select
End Function

Function DlgMnemonic (L)
    DlgMnemonic = 0
    For i = 1 To nCtl
        kd = dk(i)
        If kd = 1 Or kd = 2 Or kd = 4 Or kd = 5 Then
            p = InStr(dt$(i), "&")
            If p > 0 And den(i) <> 0 Then
                If UCase$(Mid$(dt$(i), p + 1, 1)) = Chr$(L) Then
                    Select Case kd
                        Case 2
                            DlgMnemonic = did(i): Exit Function
                        Case 4
                            dv(i) = 1 - dv(i): dlgFocus = i
                            DlgMnemonic = 1000 + i: Exit Function
                        Case 5
                            SetRadio i: dlgFocus = i
                            DlgMnemonic = 1000 + i: Exit Function
                        Case Else
                            For j = i + 1 To nCtl
                                If Focusable(j) Then
                                    dlgFocus = j
                                    If dk(j) = 3 Then dall(j) = -1: dcar(j) = Len(dt$(j))
                                    Exit Function
                                End If
                            Next
                            Exit Function
                    End Select
                End If
            End If
        End If
    Next
End Function

Function DlgMouse (ox, oy)
    DlgMouse = 0
    If dlgDrag Then
        If mb1 Then
            dlgX = mx - dlgDX: dlgY = my - dlgDY
        Else
            dlgDrag = 0
        End If
        Exit Function
    End If
    If dlgPress > 0 Then
        If mb1 = 0 Then
            i = dlgPress: dlgPress = 0
            If InCtl(i, ox, oy) Then DlgMouse = did(i)
        End If
        Exit Function
    End If
    If mWheel <> 0 Then
        For i = 1 To nCtl
            If dk(i) = 6 Then
                If InCtl(i, ox, oy) Then
                    dtop(i) = dtop(i) + mWheel * 3
                    ListClamp i
                End If
            End If
        Next
    End If
    If mPress = 0 Then Exit Function
    If mx >= dlgX + dlgW - 22 And mx <= dlgX + dlgW - 6 And my >= dlgY + 5 And my <= dlgY + 19 Then DlgMouse = 2: Exit Function
    If mx >= dlgX And mx < dlgX + dlgW And my >= dlgY And my < dlgY + 22 Then
        dlgDrag = -1: dlgDX = mx - dlgX: dlgDY = my - dlgY
        Exit Function
    End If
    For i = 1 To nCtl
        If den(i) <> 0 Then
            If InCtl(i, ox, oy) Then
                x = ox + dx1(i): y = oy + dy1(i)
                Select Case dk(i)
                    Case 2
                        dlgPress = i: dlgFocus = i
                        Exit Function
                    Case 3
                        dlgFocus = i: dall(i) = 0
                        rx = mx - (x + 4)
                        s$ = dt$(i): cpos = Len(s$)
                        For j = 0 To Len(s$)
                            If TextW(Left$(s$, j)) >= rx Then cpos = j: Exit For
                        Next
                        dcar(i) = cpos
                        blinkT = Timer(.001)
                        Exit Function
                    Case 4
                        dv(i) = 1 - dv(i): dlgFocus = i
                        DlgMouse = 1000 + i: Exit Function
                    Case 5
                        SetRadio i: dlgFocus = i
                        DlgMouse = 1000 + i: Exit Function
                    Case 6
                        dlgFocus = i
                        ih = uiFH + 2
                        vis = (dh(i) - 4) \ ih
                        If dn(i) > vis And mx >= x + dw(i) - 18 Then
                            rel = my - (y + 2): L = dh(i) - 4
                            If rel < 16 Then
                                dtop(i) = dtop(i) - 1
                            ElseIf rel >= L - 16 Then
                                dtop(i) = dtop(i) + 1
                            Else
                                ThumbGeom L - 32, dtop(i) * ih, dn(i) * ih, vis * ih, tp, tlen
                                If rel - 16 < tp Then
                                    dtop(i) = dtop(i) - vis
                                ElseIf rel - 16 >= tp + tlen Then
                                    dtop(i) = dtop(i) + vis
                                End If
                            End If
                            ListClamp i
                            Exit Function
                        End If
                        it = dtop(i) + (my - y - 2) \ ih
                        If it >= 0 And it < dn(i) Then
                            t# = Timer(.001)
                            If it = dlgLastItem And t# - dlgLastT < 0.45 Then dlgDbl = -1 Else dlgDbl = 0
                            dlgLastItem = it: dlgLastT = t#
                            dv(i) = it
                            DlgMouse = 1000 + i
                        End If
                        Exit Function
                    Case 8
                        dlgFocus = i
                        For j = 0 To dn(i) - 1
                            popItem$(j) = dl$(i, j)
                            If dg(i) = 1 And j <= 15 Then popCol(j) = palRGB(j)
                        Next
                        r = PopupList(x, y + dh(i), dw(i), dn(i), dv(i), dg(i))
                        If r >= 0 Then dv(i) = r: DlgMouse = 1000 + i
                        Exit Function
                End Select
            End If
        End If
    Next
End Function

Sub DlgDraw
    _PutImage (0, 0), dlgBg, scrImg
    x = dlgX: y = dlgY: w = dlgW: h = dlgH
    Line (x, y)-(x + w - 1, y + h - 1), cFace, BF
    Bevel x, y, x + w - 1, y + h - 1, 1
    tx1 = x + 3: tx2 = x + w - 4: ty1 = y + 3: ty2 = y + 20
    span = tx2 - tx1 + 1
    For gx = tx1 To tx2
        t# = (gx - tx1) / span
        Line (gx, ty1)-(gx, ty2), _RGB32(10 + 156 * t#, 36 + 166 * t#, 106 + 134 * t#)
    Next
    UseFont uiBold
    Txt tx1 + 4, ty1 + (18 - uiFH) \ 2, dlgTitle$, cWhite
    UseFont uiFont
    clX = tx2 - 17: clY = ty1 + 2
    Line (clX, clY)-(clX + 15, clY + 13), cFace, BF
    Bevel clX, clY, clX + 15, clY + 13, 1
    Line (clX + 4, clY + 3)-(clX + 10, clY + 9), cBlack
    Line (clX + 5, clY + 3)-(clX + 11, clY + 9), cBlack
    Line (clX + 10, clY + 3)-(clX + 4, clY + 9), cBlack
    Line (clX + 11, clY + 3)-(clX + 5, clY + 9), cBlack
    ox = x + 4: oy = y + 25
    For i = 1 To nCtl
        DrawCtl i, ox, oy
    Next
End Sub

Sub DrawCtl (i, ox, oy)
    Dim lc As _Unsigned Long
    x = ox + dx1(i): y = oy + dy1(i): w = dw(i): h = dh(i)
    foc = (i = dlgFocus)
    Select Case dk(i)
        Case 1
            If den(i) Then
                TxtMn x, y, dt$(i), cBlack
            Else
                TxtMn x + 1, y + 1, dt$(i), cWhite
                TxtMn x, y, dt$(i), cShadow
            End If
        Case 2
            pr = 0
            If dlgPress = i And mb1 <> 0 Then
                If InCtl(i, ox, oy) Then pr = -1
            End If
            Line (x, y)-(x + w - 1, y + h - 1), cFace, BF
            d = 0
            If ddef(i) <> 0 Or foc <> 0 Then
                Line (x, y)-(x + w - 1, y + h - 1), cBlack, B
                d = 1
            End If
            If pr Then
                Line (x + d, y + d)-(x + w - 1 - d, y + h - 1 - d), cShadow, B
                ofs = 1
            Else
                Bevel x + d, y + d, x + w - 1 - d, y + h - 1 - d, 1
                ofs = 0
            End If
            lab$ = dt$(i)
            tw = TextW(StripAmp$(lab$))
            tx = x + (w - tw) \ 2 + ofs: ty = y + (h - uiFH) \ 2 + ofs
            If den(i) Then
                TxtMn tx, ty, lab$, cBlack
            Else
                TxtMn tx + 1, ty + 1, lab$, cWhite
                TxtMn tx, ty, lab$, cShadow
            End If
            If foc Then FocusRect x + 4, y + 4, x + w - 5, y + h - 5
        Case 3
            Bevel x, y, x + w - 1, y + h - 1, 2
            Line (x + 2, y + 2)-(x + w - 3, y + h - 3), cWhite, BF
            s$ = dt$(i)
            cp = dcar(i)
            If cp > Len(s$) Then cp = Len(s$)
            st0 = 1
            Do While st0 < cp
                If TextW(Mid$(s$, st0, cp - st0 + 1)) <= w - 10 Then Exit Do
                st0 = st0 + 1
            Loop
            vis$ = Mid$(s$, st0)
            Do While Len(vis$) > 0
                If TextW(vis$) <= w - 8 Then Exit Do
                vis$ = Left$(vis$, Len(vis$) - 1)
            Loop
            ty = y + (h - uiFH) \ 2
            If foc <> 0 And dall(i) <> 0 And vis$ <> "" Then
                Line (x + 3, ty)-(x + 4 + TextW(vis$), ty + uiFH - 1), cHi, BF
                Txt x + 4, ty, vis$, cWhite
            Else
                Txt x + 4, ty, vis$, cBlack
                If foc <> 0 And CaretOn <> 0 Then
                    cl = cp - st0 + 1
                    If cl < 0 Then cl = 0
                    cx0 = x + 4 + TextW(Mid$(s$, st0, cl))
                    Line (cx0, ty)-(cx0, ty + uiFH - 1), cBlack
                End If
            End If
        Case 4
            by0 = y + (h - 13) \ 2
            Bevel x, by0, x + 12, by0 + 12, 2
            If den(i) Then
                Line (x + 2, by0 + 2)-(x + 10, by0 + 10), cWhite, BF
                lc = cBlack
            Else
                Line (x + 2, by0 + 2)-(x + 10, by0 + 10), cFace, BF
                lc = cShadow
            End If
            If dv(i) Then CheckGlyph x + 3, by0 + 6, lc
            tx = x + 18: ty = y + (h - uiFH) \ 2
            TxtMn tx, ty, dt$(i), lc
            If foc Then FocusRect tx - 2, ty - 1, tx + TextW(StripAmp$(dt$(i))) + 1, ty + uiFH
        Case 5
            cx0 = x + 6: cy0 = y + h \ 2
            For r = -4 To 4
                ww = Int(Sqr(16 - r * r) + 0.5)
                Line (cx0 - ww, cy0 + r)-(cx0 + ww, cy0 + r), cWhite
            Next
            Circle (cx0, cy0), 5, cShadow, 0.785, 3.927
            Circle (cx0, cy0), 5, cWhite, 3.927, 6.283
            Circle (cx0, cy0), 5, cWhite, 0, 0.785
            Circle (cx0, cy0), 4, cDark, 0.785, 3.927
            If dv(i) Then
                Line (cx0 - 1, cy0 - 1)-(cx0 + 1, cy0 + 1), cBlack, BF
                PSet (cx0, cy0 - 2), cBlack: PSet (cx0, cy0 + 2), cBlack
                PSet (cx0 - 2, cy0), cBlack: PSet (cx0 + 2, cy0), cBlack
            End If
            tx = x + 16: ty = y + (h - uiFH) \ 2
            TxtMn tx, ty, dt$(i), cBlack
            If foc Then FocusRect tx - 2, ty - 1, tx + TextW(StripAmp$(dt$(i))) + 1, ty + uiFH
        Case 6
            Bevel x, y, x + w - 1, y + h - 1, 2
            Line (x + 2, y + 2)-(x + w - 3, y + h - 3), cWhite, BF
            ih = uiFH + 2
            vis = (h - 4) \ ih
            sb = 0
            If dn(i) > vis Then sb = 16
            For r = 0 To vis - 1
                it = dtop(i) + r
                If it < dn(i) Then
                    iy = y + 2 + r * ih
                    If it = dv(i) Then
                        Line (x + 2, iy)-(x + w - 3 - sb, iy + ih - 1), cHi, BF
                        Txt x + 4, iy + 1, dl$(i, it), cWhite
                    Else
                        Txt x + 4, iy + 1, dl$(i, it), cBlack
                    End If
                End If
            Next
            If sb > 0 Then DrawVScroll x + w - 2 - 16, y + 2, h - 4, dtop(i) * ih, dn(i) * ih, vis * ih
        Case 7
            ty = y + uiFH \ 2
            Line (x + 1, ty + 1)-(x + w - 1, y + h - 1), cWhite, B
            Line (x, ty)-(x + w - 2, y + h - 2), cShadow, B
            tw = TextW(StripAmp$(dt$(i)))
            Line (x + 6, y)-(x + 10 + tw, y + uiFH), cFace, BF
            TxtMn x + 8, y, dt$(i), cBlack
        Case 8
            Bevel x, y, x + w - 1, y + h - 1, 2
            Line (x + 2, y + 2)-(x + w - 3, y + h - 3), cWhite, BF
            bx0 = x + w - 2 - 16
            Line (bx0, y + 2)-(x + w - 3, y + h - 3), cFace, BF
            Bevel bx0, y + 2, x + w - 3, y + h - 3, 1
            ArrowGlyph bx0 + 8, y + h \ 2, 2, cBlack
            t$ = ""
            If dv(i) >= 0 And dv(i) < dn(i) Then t$ = dl$(i, dv(i))
            ty = y + (h - uiFH) \ 2
            tx = x + 4
            If foc Then
                Line (x + 3, y + 3)-(bx0 - 2, y + h - 4), cHi, BF
                lc = cWhite
            Else
                lc = cBlack
            End If
            If dg(i) = 1 And dv(i) >= 0 And dv(i) <= 15 Then
                v = palRGB(dv(i))
                Line (x + 5, y + 5)-(x + 25, y + h - 6), _RGB32((v \ 65536) And 255, (v \ 256) And 255, v And 255), BF
                Line (x + 5, y + 5)-(x + 25, y + h - 6), cBlack, B
                tx = x + 31
            End If
            Txt tx, ty, t$, lc
        Case 9
            DrawCustom did(i), x, y, w, h
    End Select
End Sub

Sub DrawCustom (id, x, y, w, h)
    Dim col As _Unsigned Long
    Select Case id
        Case 900
            ' font sample
            tmp = _NewImage(w, h, 32)
            _Dest tmp
            Line (0, 0)-(w - 1, h - 1), cFace, BF
            hs = fdSz
            If hs > 144 Then hs = 144
            sl = GetSlot(fdFace, hs, fdSt And 3)
            _Font Slot(sl).hnd, tmp
            _PrintMode _KeepBackground , tmp
            s$ = "AaBbYyZz"
            tw = 0
            For j = 1 To Len(s$)
                tw = tw + CharW(sl, Asc(s$, j))
            Next
            px = (w - tw) \ 2: py = (h - Slot(sl).fh) \ 2
            v = fdCo
            col = _RGB32((v \ 65536) And 255, (v \ 256) And 255, v And 255)
            _Dest tmp
            Color col
            For j = 1 To Len(s$)
                _PrintString (px, py), Mid$(s$, j, 1)
                If Slot(sl).fakeB Then _PrintString (px + 1, py), Mid$(s$, j, 1)
                px = px + CharW(sl, Asc(s$, j))
            Next
            bl = py + Slot(sl).ac
            th = 1 + Slot(sl).fh \ 28
            sx0 = (w - tw) \ 2
            If (fdSt And 4) <> 0 Then Line (sx0, bl + 1)-(sx0 + tw - 1, bl + th), col, BF
            If (fdSt And 8) <> 0 Then
                sy = bl - (Slot(sl).ac * 3) \ 10
                Line (sx0, sy)-(sx0 + tw - 1, sy + th - 1), col, BF
            End If
            _Dest scrImg
            _PutImage (x, y), tmp, scrImg
            _FreeImage tmp
        Case 901
            _PutImage (x, y)-(x + 31, y + 31), iconImg(1), scrImg
        Case 902
            Line (x, y)-(x + w - 1, y), cShadow
            Line (x, y + 1)-(x + w - 1, y + 1), cWhite
        Case 903
            DrawPagePreview x, y, w, h
    End Select
End Sub

'=====================================================================
'  THE DIALOGS
'=====================================================================
Sub DlgFind (withRep)
    If caret <> anchor Then
        a = MinL(caret, anchor): b = MaxL(caret, anchor)
        If b - a < 80 Then
            t$ = PlainRange$(a, b)
            If InStr(t$, Chr$(13)) = 0 Then findStr$ = t$
        End If
    End If
    If withRep Then
        DlgBegin "Replace", 380, 160
    Else
        DlgBegin "Find", 380, 112
    End If
    z = AddCtl(1, 8, 12, 82, 16, "Fi&nd what:", 0)
    eF = AddCtl(3, 92, 8, 180, 21, findStr$, 0)
    yy = 40: eR = 0: bR = 0: bA = 0
    If withRep Then
        z = AddCtl(1, 8, 44, 84, 16, "Re&place with:", 0)
        eR = AddCtl(3, 92, 40, 180, 21, replStr$, 0)
        yy = 72
    End If
    cW = AddCtl(4, 8, yy + 4, 200, 18, "Match &whole word only", 0)
    If findWord Then dv(cW) = 1
    cC = AddCtl(4, 8, yy + 26, 200, 18, "Match &case", 0)
    If findCase Then dv(cC) = 1
    bF = AddCtl(2, 284, 8, 84, 23, "&Find Next", 10)
    ddef(bF) = -1
    If withRep Then
        bR = AddCtl(2, 284, 36, 84, 23, "&Replace", 11)
        bA = AddCtl(2, 284, 64, 84, 23, "Replace &All", 12)
        bCn = AddCtl(2, 284, 92, 84, 23, "Cancel", 2)
    Else
        bCn = AddCtl(2, 284, 36, 84, 23, "Cancel", 2)
    End If
    dlgFocus = eF
    Do
        en = (dt$(eF) <> "")
        den(bF) = en
        If withRep Then den(bR) = en: den(bA) = en
        r = DlgRun
        findStr$ = dt$(eF)
        If withRep Then replStr$ = dt$(eR)
        findWord = dv(cW): findCase = dv(cC)
        Select Case r
            Case 2
                Exit Do
            Case 10
                If findStr$ <> "" Then
                    DoFindNext MaxL(caret, anchor)
                    RefreshMain
                End If
            Case 11
                If findStr$ <> "" Then
                    ReplaceOne
                    RefreshMain
                End If
            Case 12
                If findStr$ <> "" Then
                    ReplaceAll
                    RefreshMain
                End If
        End Select
    Loop
    DlgEnd
End Sub

Sub DlgFont
    DlgBegin "Font", 444, 344
    z = AddCtl(1, 8, 8, 150, 16, "&Font:", 0)
    eF = AddCtl(3, 8, 24, 166, 21, faceName$(insF), 0)
    lF = AddCtl(6, 8, 46, 166, 124, "", 0)
    For i = 1 To nFace
        dl$(lF, i - 1) = faceName$(i)
    Next
    dn(lF) = nFace: dv(lF) = insF - 1
    ListEnsure lF
    z = AddCtl(1, 182, 8, 110, 16, "F&ont style:", 0)
    sIdx = 0
    If (insSt And 2) <> 0 Then sIdx = 1
    If (insSt And 1) <> 0 Then sIdx = sIdx + 2
    styles$ = "Regular,Italic,Bold,Bold Italic"
    eS = AddCtl(3, 182, 24, 112, 21, Piece$(styles$, sIdx), 0)
    lS = AddCtl(6, 182, 46, 112, 124, "", 0)
    For i = 0 To 3
        dl$(lS, i) = Piece$(styles$, i)
    Next
    dn(lS) = 4: dv(lS) = sIdx
    z = AddCtl(1, 302, 8, 60, 16, "&Size:", 0)
    eZ = AddCtl(3, 302, 24, 58, 21, SizeText$(insSz), 0)
    lZ = AddCtl(6, 302, 46, 58, 124, "", 0)
    sl$ = SizeList$
    n = 0
    Do
        t$ = Piece$(sl$, n)
        If t$ = "" Then Exit Do
        dl$(lZ, n) = t$
        If Val(t$) * 2 = insSz Then dv(lZ) = n
        n = n + 1
    Loop
    dn(lZ) = n
    ListEnsure lZ
    bOK = AddCtl(2, 368, 24, 66, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 368, 52, 66, 23, "Cancel", 2)
    z = AddCtl(7, 8, 178, 166, 120, "Effects", 0)
    cS = AddCtl(4, 18, 198, 140, 18, "Stri&keout", 0)
    If (insSt And 8) <> 0 Then dv(cS) = 1
    cU = AddCtl(4, 18, 220, 140, 18, "&Underline", 0)
    If (insSt And 4) <> 0 Then dv(cU) = 1
    z = AddCtl(1, 18, 246, 60, 16, "&Color:", 0)
    dC = AddCtl(8, 18, 264, 146, 21, "", 0)
    dg(dC) = 1
    For i = 0 To 15
        dl$(dC, i) = palName$(i)
        If palRGB(i) = insCo Then dv(dC) = i
    Next
    dn(dC) = 16
    z = AddCtl(7, 182, 178, 252, 78, "Sample", 0)
    z = AddCtl(9, 190, 196, 236, 52, "", 900)
    z = AddCtl(1, 182, 262, 60, 16, "Sc&ript:", 0)
    dS = AddCtl(8, 182, 280, 252, 21, "", 0)
    dl$(dS, 0) = "Western": dn(dS) = 1
    dlgFocus = eF: dall(eF) = -1
    cF = 0: cZ = 0: cSt = 0: cUl = 0: cSk = 0: cCo = 0
    Do
        fdFace = dv(lF) + 1
        v# = Val(dt$(eZ))
        If v# < 1 Then v# = insSz / 2
        If v# > 800 Then v# = 800
        fdSz = Int(v# * 2 + 0.5)
        sb = 0
        If dv(lS) = 1 Or dv(lS) = 3 Then sb = 2
        If dv(lS) >= 2 Then sb = sb + 1
        fdSt = sb + 4 * dv(cU) + 8 * dv(cS)
        fdCo = palRGB(dv(dC))
        r = DlgRun
        If r = 1 Or r = 2 Then Exit Do
        If r = 1000 + lF Then dt$(eF) = dl$(lF, dv(lF)): cF = -1
        If r = 1000 + eF Then
            u$ = UCase$(dt$(eF))
            If u$ <> "" Then
                For i = 1 To nFace
                    If Left$(UCase$(faceName$(i)), Len(u$)) = u$ Then
                        dv(lF) = i - 1
                        ListEnsure lF
                        Exit For
                    End If
                Next
            End If
            cF = -1
        End If
        If r = 1000 + lS Then dt$(eS) = dl$(lS, dv(lS)): cSt = -1
        If r = 1000 + eS Then
            u$ = UCase$(dt$(eS))
            If u$ <> "" Then
                For i = 0 To 3
                    If Left$(UCase$(dl$(lS, i)), Len(u$)) = u$ Then dv(lS) = i: Exit For
                Next
            End If
            cSt = -1
        End If
        If r = 1000 + lZ Then dt$(eZ) = dl$(lZ, dv(lZ)): cZ = -1
        If r = 1000 + eZ Then cZ = -1
        If r = 1000 + cU Then cUl = -1
        If r = 1000 + cS Then cSk = -1
        If r = 1000 + dC Then cCo = -1
    Loop
    DlgEnd
    If r <> 1 Then Exit Sub
    If caret <> anchor Then
        BeginEdit 0
        a = MinL(caret, anchor): b = MaxL(caret, anchor)
        For k = a To b - 1
            If cF Then Doc(k).f = fdFace
            If cZ Then Doc(k).sz = fdSz
            If cSt Then Doc(k).st = (Doc(k).st And Not 3) Or (fdSt And 3)
            If cUl Then Doc(k).st = (Doc(k).st And Not 4) Or (fdSt And 4)
            If cSk Then Doc(k).st = (Doc(k).st And Not 8) Or (fdSt And 8)
            If cCo Then Doc(k).co = fdCo
        Next
        AfterEdit
    Else
        If cF Then insF = fdFace
        If cZ Then insSz = fdSz
        If cSt Then insSt = (insSt And Not 3) Or (fdSt And 3)
        If cUl Then insSt = (insSt And Not 4) Or (fdSt And 4)
        If cSk Then insSt = (insSt And Not 8) Or (fdSt And 8)
        If cCo Then insCo = fdCo
        insLock = -1
        ApplyToEmptyPara
        needRender = -1
    End If
End Sub

Sub DlgPara
    pe = ParaEnd(caret)
    DlgBegin "Paragraph", 304, 200
    z = AddCtl(7, 8, 4, 196, 112, "Indentation", 0)
    z = AddCtl(1, 18, 28, 80, 16, "&Left:", 0)
    eL = AddCtl(3, 104, 24, 90, 21, FmtUnits$(Doc(pe).li), 0)
    z = AddCtl(1, 18, 58, 80, 16, "&Right:", 0)
    eR = AddCtl(3, 104, 54, 90, 21, FmtUnits$(Doc(pe).ri), 0)
    z = AddCtl(1, 18, 88, 80, 16, "&First line:", 0)
    eI = AddCtl(3, 104, 84, 90, 21, FmtUnits$(Doc(pe).fi), 0)
    z = AddCtl(1, 8, 132, 80, 16, "&Alignment:", 0)
    dA = AddCtl(8, 104, 128, 100, 21, "", 0)
    dl$(dA, 0) = "Left": dl$(dA, 1) = "Right": dl$(dA, 2) = "Center": dn(dA) = 3
    Select Case Doc(pe).al
        Case 1: dv(dA) = 2
        Case 2: dv(dA) = 1
        Case Else: dv(dA) = 0
    End Select
    bOK = AddCtl(2, 216, 10, 76, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 216, 38, 76, 23, "Cancel", 2)
    dlgFocus = eL
    Do
        r = DlgRun
    Loop Until r = 1 Or r = 2
    DlgEnd
    If r <> 1 Then Exit Sub
    li = ParseUnits(dt$(eL)): ri = ParseUnits(dt$(eR)): fi = ParseUnits(dt$(eI))
    If li < 0 Then li = 0
    If ri < 0 Then ri = 0
    If li > 30000 Then li = 30000
    If ri > 30000 Then ri = 30000
    If fi > 30000 Then fi = 30000
    If li + fi < 0 Then fi = -li
    Select Case dv(dA)
        Case 1: al = 2
        Case 2: al = 1
        Case Else: al = 0
    End Select
    BeginEdit 0
    SelParaRange pe1, pe2
    For k = pe1 To pe2
        If Doc(k).c = 13 Then
            Doc(k).li = li: Doc(k).ri = ri: Doc(k).fi = fi: Doc(k).al = al
        End If
    Next
    AfterEdit
End Sub

Sub DlgDateTime
    d$ = Date$: t$ = Time$
    mo = Val(Left$(d$, 2)): dd = Val(Mid$(d$, 4, 2)): yr = Val(Mid$(d$, 7, 4))
    hh = Val(Left$(t$, 2)): mi = Val(Mid$(t$, 4, 2)): ss = Val(Mid$(t$, 7, 2))
    mn$ = Piece$("January,February,March,April,May,June,July,August,September,October,November,December", mo - 1)
    dayN$ = Piece$("Sunday,Monday,Tuesday,Wednesday,Thursday,Friday,Saturday", DayOfWeek(yr, mo, dd))
    h12 = hh Mod 12
    If h12 = 0 Then h12 = 12
    If hh >= 12 Then ap$ = "PM" Else ap$ = "AM"
    DlgBegin "Date and Time", 304, 282
    z = AddCtl(1, 8, 8, 180, 16, "&Available formats:", 0)
    lst = AddCtl(6, 8, 26, 196, 218, "", 0)
    dl$(lst, 0) = Z2$(dd) + "/" + Z2$(mo) + "/" + NumS$(yr)
    dl$(lst, 1) = Z2$(dd) + "/" + Z2$(mo) + "/" + Z2$(yr Mod 100)
    dl$(lst, 2) = NumS$(dd) + "/" + NumS$(mo) + "/" + Z2$(yr Mod 100)
    dl$(lst, 3) = NumS$(dd) + "." + NumS$(mo) + "." + Z2$(yr Mod 100)
    dl$(lst, 4) = NumS$(yr) + "-" + Z2$(mo) + "-" + Z2$(dd)
    dl$(lst, 5) = Z2$(dd) + " " + mn$ + " " + NumS$(yr)
    dl$(lst, 6) = NumS$(dd) + " " + mn$ + " " + NumS$(yr)
    dl$(lst, 7) = dayN$ + ", " + NumS$(dd) + " " + mn$ + " " + NumS$(yr)
    dl$(lst, 8) = NumS$(mo) + "/" + NumS$(dd) + "/" + NumS$(yr)
    dl$(lst, 9) = dayN$ + ", " + mn$ + " " + Z2$(dd) + ", " + NumS$(yr)
    dl$(lst, 10) = Z2$(hh) + ":" + Z2$(mi) + ":" + Z2$(ss)
    dl$(lst, 11) = NumS$(hh) + ":" + Z2$(mi) + ":" + Z2$(ss)
    dl$(lst, 12) = NumS$(h12) + ":" + Z2$(mi) + ":" + Z2$(ss) + " " + ap$
    dl$(lst, 13) = Z2$(hh) + ":" + Z2$(mi)
    dn(lst) = 14: dv(lst) = 0
    bOK = AddCtl(2, 216, 26, 76, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 216, 54, 76, 23, "Cancel", 2)
    dlgFocus = lst
    Do
        r = DlgRun
        If r = 1000 + lst And dlgDbl <> 0 Then r = 1
    Loop Until r = 1 Or r = 2
    s$ = dl$(lst, dv(lst))
    DlgEnd
    If r = 1 Then InsertTyped s$
End Sub

Sub DlgOptions
    DlgBegin "Options", 334, 284
    z = AddCtl(7, 8, 4, 150, 72, "Measurement units", 0)
    rI = AddCtl(5, 18, 24, 130, 18, "&Inches", 0): dg(rI) = 1
    rC = AddCtl(5, 18, 46, 130, 18, "&Centimeters", 0): dg(rC) = 1
    If unitMode = 1 Then dv(rC) = 1 Else dv(rI) = 1
    z = AddCtl(7, 166, 4, 156, 96, "Word wrap", 0)
    rN = AddCtl(5, 176, 24, 140, 18, "&No wrap", 0): dg(rN) = 2
    rW = AddCtl(5, 176, 46, 140, 18, "Wrap to &window", 0): dg(rW) = 2
    rR = AddCtl(5, 176, 68, 140, 18, "Wrap to r&uler", 0): dg(rR) = 2
    Select Case wrapMode
        Case 0: dv(rN) = 1
        Case 1: dv(rW) = 1
        Case Else: dv(rR) = 1
    End Select
    z = AddCtl(7, 8, 84, 150, 112, "Toolbars", 0)
    k1 = AddCtl(4, 18, 104, 130, 18, "&Toolbar", 0)
    k2 = AddCtl(4, 18, 126, 130, 18, "&Format bar", 0)
    k3 = AddCtl(4, 18, 148, 130, 18, "&Ruler", 0)
    k4 = AddCtl(4, 18, 170, 130, 18, "&Status bar", 0)
    k5 = AddCtl(4, 8, 204, 300, 18, "Windows 2000 tit&le bar", 0)
    If wantFrame Then dv(k5) = 1
    If isWin = 0 Then den(k5) = 0
    k6 = AddCtl(4, 8, 226, 300, 18, "Open &maximised", 0)
    If openMax Then dv(k6) = 1
    If isWin = 0 Then den(k6) = 0
    If showTB Then dv(k1) = 1
    If showFB Then dv(k2) = 1
    If showRuler Then dv(k3) = 1
    If showSB Then dv(k4) = 1
    bOK = AddCtl(2, 168, 172, 72, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 248, 172, 72, 23, "Cancel", 2)
    dlgFocus = bOK
    Do
        r = DlgRun
    Loop Until r = 1 Or r = 2
    DlgEnd
    If r <> 1 Then Exit Sub
    If dv(rC) Then unitMode = 1 Else unitMode = 0
    If dv(rN) Then wrapMode = 0
    If dv(rW) Then wrapMode = 1
    If dv(rR) Then wrapMode = 2
    showTB = (dv(k1) <> 0): showFB = (dv(k2) <> 0)
    showRuler = (dv(k3) <> 0): showSB = (dv(k4) <> 0)
    openMax = (dv(k6) <> 0)
    If (dv(k5) <> 0) <> (wantFrame <> 0) Then
        wantFrame = (dv(k5) <> 0)
        If wantFrame Then ApplyFrame Else RemoveFrame
    End If
    scrollX = 0
    ViewChanged
    wantCaret = -1
End Sub

Sub DlgAbout
    DlgBegin "About " + APPNAME, 370, 212
    z = AddCtl(9, 12, 12, 32, 32, "", 901)
    z = AddCtl(1, 60, 12, 290, 16, APPNAME + " for QB64 Phoenix Edition", 0)
    z = AddCtl(1, 60, 30, 290, 16, "Version " + APPVER, 0)
    z = AddCtl(1, 60, 54, 290, 16, "A Windows 2000 WordPad-style word processor.", 0)
    z = AddCtl(1, 60, 72, 290, 16, "Opens and saves Rich Text (.rtf) and text (.txt).", 0)
    z = AddCtl(9, 60, 98, 290, 2, "", 902)
    z = AddCtl(1, 60, 108, 290, 16, "Fonts found: " + NumS$(nFace), 0)
    bOK = AddCtl(2, 280, 150, 76, 23, "OK", 1)
    ddef(bOK) = -1
    Do
        r = DlgRun
    Loop Until r = 1 Or r = 2
    DlgEnd
End Sub

'=====================================================================
'  SMALL HELPERS
'=====================================================================
Function MinL (a, b)
    If a < b Then MinL = a Else MinL = b
End Function

Function MaxL (a, b)
    If a > b Then MaxL = a Else MaxL = b
End Function

Function RgbV (r, g, b)
    rr = r: gg = g: bb = b
    If rr > 255 Then rr = 255
    If gg > 255 Then gg = 255
    If bb > 255 Then bb = 255
    RgbV = rr * 65536 + gg * 256 + bb
End Function

Function NumS$ (v)
    NumS$ = LTrim$(Str$(v))
End Function

Function Z2$ (v)
    Z2$ = Right$("0" + LTrim$(Str$(v)), 2)
End Function

Function StripAmp$ (s$)
    p = InStr(s$, "&")
    If p = 0 Then StripAmp$ = s$ Else StripAmp$ = Left$(s$, p - 1) + Mid$(s$, p + 1)
End Function

Function Piece$ (s$, idx)
    Piece$ = ""
    p = 1
    For i = 1 To idx
        q = InStr(p, s$, ",")
        If q = 0 Then Exit Function
        p = q + 1
    Next
    q = InStr(p, s$, ",")
    If q = 0 Then Piece$ = Mid$(s$, p) Else Piece$ = Mid$(s$, p, q - p)
End Function

Function SizeText$ (hs)
    s$ = NumS$(hs \ 2)
    If (hs Mod 2) = 1 Then s$ = s$ + ".5"
    SizeText$ = s$
End Function

Function DayOfWeek (y0, m0, d0)
    y = y0
    If m0 < 3 Then y = y - 1
    DayOfWeek = (y + y \ 4 - y \ 100 + y \ 400 + Val(Mid$("032503514624", m0, 1)) + d0) Mod 7
End Function

Function FmtUnits$ (tw)
    If unitMode = 1 Then ut = 567 Else ut = 1440
    a = Abs(tw)
    hv = Int(a * 100# / ut + 0.5)
    s$ = NumS$(hv \ 100)
    fr = hv Mod 100
    If fr <> 0 Then
        f$ = Z2$(fr)
        If Right$(f$, 1) = "0" Then f$ = Left$(f$, 1)
        s$ = s$ + "." + f$
    End If
    If tw < 0 And hv <> 0 Then s$ = "-" + s$
    If unitMode = 1 Then s$ = s$ + " cm" Else s$ = s$ + Chr$(34)
    FmtUnits$ = s$
End Function

Function ParseUnits (t$)
    u$ = LCase$(LTrim$(RTrim$(t$)))
    um = unitMode
    If Right$(u$, 2) = "cm" Then
        um = 1: u$ = Left$(u$, Len(u$) - 2)
    ElseIf Right$(u$, 2) = "in" Then
        um = 0: u$ = Left$(u$, Len(u$) - 2)
    ElseIf Right$(u$, 2) = "pt" Then
        um = 2: u$ = Left$(u$, Len(u$) - 2)
    ElseIf Right$(u$, 1) = Chr$(34) Then
        um = 0: u$ = Left$(u$, Len(u$) - 1)
    End If
    v# = Val(u$)
    Select Case um
        Case 1: tw# = v# * 567
        Case 2: tw# = v# * 20
        Case Else: tw# = v# * 1440
    End Select
    If tw# > 30000 Then tw# = 30000
    If tw# < -30000 Then tw# = -30000
    ParseUnits = Int(tw# + 0.5)
End Function

'=====================================================================
'  PAGE SETUP, PAGINATION, PRINT PREVIEW AND PRINTING
'  Pages are laid out and drawn at PRSCALE x 96 dpi (288 dpi) so the
'  preview shows exactly the same line breaks that will be printed.
'=====================================================================
Sub InitPapers
    paperName$(1) = "A4": paperW(1) = 11906: paperH(1) = 16838
    paperName$(2) = "Letter": paperW(2) = 12240: paperH(2) = 15840
    paperName$(3) = "Legal": paperW(3) = 12240: paperH(3) = 20160
    paperName$(4) = "A5": paperW(4) = 8391: paperH(4) = 11906
    paperName$(5) = "B5 (JIS)": paperW(5) = 10319: paperH(5) = 14571
    paperName$(6) = "Executive": paperW(6) = 10440: paperH(6) = 15120
End Sub

Function PageWTw
    If pgLand Then PageWTw = paperH(pgPaper) Else PageWTw = paperW(pgPaper)
End Function

Function PageHTw
    If pgLand Then PageHTw = paperW(pgPaper) Else PageHTw = paperH(pgPaper)
End Function

Function PageTextH
    v = (PageHTw - pgMT - pgMB) \ 15
    If v < 96 Then v = 96
    PageTextH = v
End Function

Sub RecalcPage
    If pgPaper < 1 Or pgPaper > 6 Then pgPaper = 1
    If pgML < 0 Then pgML = 0
    If pgMR < 0 Then pgMR = 0
    If pgMT < 0 Then pgMT = 0
    If pgMB < 0 Then pgMB = 0
    tw = PageWTw - pgML - pgMR
    If tw < 1440 Then tw = 1440
    rulerWrap = tw \ 15
End Sub

Sub BuildPages
    gScale = PRSCALE: printMode = -1
    DoLayout
    If nL > UBound(PLn) Then ReDim PLn(0 To nL) As LnT
    For i = 0 To nL - 1
        PLn(i) = Ln(i)
    Next
    nPL = nL
    ph = PageTextH * PRSCALE
    nPages = 0: st0 = 0
    Do While st0 < nPL
        y0 = PLn(st0).y: la = st0
        Do While la + 1 < nPL
            If PLn(la + 1).y + PLn(la + 1).h - y0 > ph Then Exit Do
            la = la + 1
        Loop
        If nPages > UBound(pgFirst) Then
            ReDim _Preserve pgFirst(0 To nPages * 2) As Long
            ReDim _Preserve pgLast(0 To nPages * 2) As Long
        End If
        pgFirst(nPages) = st0: pgLast(nPages) = la
        nPages = nPages + 1
        st0 = la + 1
    Loop
    If nPages = 0 Then
        nPages = 1: pgFirst(0) = 0: pgLast(0) = -1
    End If
    gScale = 1: printMode = 0
    DoLayout
    needLayout = 0
End Sub

' Full-resolution image of page p (0-based), portrait or landscape as set up
Function PageImage (p)
    pw = PageWTw * PRSCALE \ 15: ph = PageHTw * PRSCALE \ 15
    img = _NewImage(pw, ph, 32)
    _Dest img
    Line (0, 0)-(pw - 1, ph - 1), cWhite, BF
    gScale = PRSCALE
    drawH = -1
    ox = pgML * PRSCALE \ 15: oy = pgMT * PRSCALE \ 15
    If p >= 0 And p < nPages Then
        If pgLast(p) >= pgFirst(p) Then
            y0 = PLn(pgFirst(p)).y
            For L = pgFirst(p) To pgLast(p)
                DrawTextLine img, PLn(L).s, PLn(L).e, PLn(L).ac, PLn(L).h, PLn(L).x0, PLn(L).bx, PLn(L).tb, ox, oy + PLn(L).y - y0, -1, -1, pw
            Next
        End If
    End If
    gScale = 1
    _Dest scrImg
    PageImage = img
End Function

' Smooth down-scaling: halve repeatedly, then a final resize
Function ScaleImage (src, tw, th)
    cur = src: own = 0
    cw0 = _Width(src): ch0 = _Height(src)
    Do While cw0 \ 2 >= tw And ch0 \ 2 >= th And cw0 > 4 And ch0 > 4
        nw = cw0 \ 2: nh = ch0 \ 2
        t = _NewImage(nw, nh, 32)
        _PutImage (0, 0)-(nw - 1, nh - 1), cur, t, (0, 0)-(cw0 - 1, ch0 - 1), _Smooth
        If own Then _FreeImage cur
        cur = t: own = -1: cw0 = nw: ch0 = nh
    Loop
    If tw < 1 Then tw = 1
    If th < 1 Then th = 1
    dst = _NewImage(tw, th, 32)
    _PutImage (0, 0)-(tw - 1, th - 1), cur, dst, (0, 0)-(cw0 - 1, ch0 - 1), _Smooth
    If own Then _FreeImage cur
    ScaleImage = dst
End Function

' Turns a landscape page a quarter-turn so it prints on portrait paper
Function RotateCCW (src)
    w = _Width(src): h = _Height(src)
    dst = _NewImage(h, w, 32)
    _MapTriangle (0, 0)-(w - 1, 0)-(0, h - 1), src To(0, w - 1)-(0, 0)-(h - 1, w - 1), dst
    _MapTriangle (w - 1, 0)-(w - 1, h - 1)-(0, h - 1), src To(0, 0)-(h - 1, 0)-(h - 1, w - 1), dst
    RotateCCW = dst
End Function

Sub PrintPages (a, b, copies)
    total = (b - a + 1) * copies: n = 0: cancel = 0
    For cpy = 1 To copies
        For p = a To b
            n = n + 1
            statusMsg$ = "Printing page " + NumS$(p + 1) + "  (" + NumS$(n) + " of " + NumS$(total) + ")...   Press Esc to stop."
            DrawAll
            Present
            img = PageImage(p)
            If pgLand Then
                r2 = RotateCCW(img)
                _FreeImage img
                img = r2
            End If
            _PrintImage img
            _FreeImage img
            Do
                k = _KeyHit
                If k = 27 Then cancel = -1
            Loop Until k = 0
            If cancel Then Exit For
        Next
        If cancel Then Exit For
    Next
    statusMsg$ = ""
    needRender = -1
End Sub

Sub DlgPrint
    BuildPages
    DlgBegin "Print", 400, 262
    z = AddCtl(7, 8, 4, 380, 66, "Printer", 0)
    z = AddCtl(1, 18, 24, 360, 16, "Name:      Windows default printer", 0)
    z = AddCtl(1, 18, 44, 360, 16, "Status:     Ready", 0)
    z = AddCtl(7, 8, 78, 222, 104, "Print range", 0)
    rA = AddCtl(5, 18, 98, 200, 18, "&All   (" + NumS$(nPages) + " pages)", 0)
    dg(rA) = 1: dv(rA) = 1
    rP = AddCtl(5, 18, 124, 62, 18, "Pa&ges", 0)
    dg(rP) = 1
    z = AddCtl(1, 82, 126, 34, 16, "&from:", 0)
    eF = AddCtl(3, 116, 122, 38, 21, "1", 0)
    z = AddCtl(1, 160, 126, 22, 16, "&to:", 0)
    eT = AddCtl(3, 182, 122, 38, 21, NumS$(nPages), 0)
    rS = AddCtl(5, 18, 152, 200, 18, "&Selection", 0)
    dg(rS) = 1: den(rS) = 0
    z = AddCtl(7, 238, 78, 150, 104, "Copies", 0)
    z = AddCtl(1, 248, 102, 130, 16, "Number of &copies:", 0)
    eC = AddCtl(3, 248, 122, 50, 21, "1", 0)
    bOK = AddCtl(2, 232, 198, 76, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 312, 198, 76, 23, "Cancel", 2)
    dlgFocus = bOK
    Do
        r = DlgRun
        If r = 1000 + eF Or r = 1000 + eT Then SetRadio rP
    Loop Until r = 1 Or r = 2
    DlgEnd
    If r <> 1 Then Exit Sub
    a = 0: b = nPages - 1
    If dv(rP) Then
        a = Val(dt$(eF)) - 1: b = Val(dt$(eT)) - 1
        If a < 0 Then a = 0
        If b > nPages - 1 Then b = nPages - 1
        If b < a Then b = a
        If a > nPages - 1 Then Exit Sub
    End If
    cp = Val(dt$(eC))
    If cp < 1 Then cp = 1
    If cp > 99 Then cp = 99
    PrintPages a, b, cp
End Sub

Sub DlgPageSetup
    psPaper = pgPaper: psLand = pgLand
    psML = pgML: psMR = pgMR: psMT = pgMT: psMB = pgMB
    DlgBegin "Page Setup", 432, 316
    z = AddCtl(9, 292, 6, 128, 196, "", 903)
    z = AddCtl(7, 8, 4, 274, 78, "Paper", 0)
    z = AddCtl(1, 18, 26, 56, 16, "Si&ze:", 0)
    dP = AddCtl(8, 82, 22, 190, 21, "", 0)
    For i = 1 To 6
        dl$(dP, i - 1) = paperName$(i)
    Next
    dn(dP) = 6: dv(dP) = pgPaper - 1
    z = AddCtl(1, 18, 52, 56, 16, "&Source:", 0)
    dSrc = AddCtl(8, 82, 48, 190, 21, "", 0)
    dl$(dSrc, 0) = "Automatically Select": dn(dSrc) = 1
    z = AddCtl(7, 8, 90, 112, 76, "Orientation", 0)
    rPo = AddCtl(5, 18, 110, 96, 18, "P&ortrait", 0)
    rLa = AddCtl(5, 18, 134, 96, 18, "L&andscape", 0)
    dg(rPo) = 1: dg(rLa) = 1
    If pgLand Then dv(rLa) = 1 Else dv(rPo) = 1
    If unitMode = 1 Then u$ = "Margins (centimeters)" Else u$ = "Margins (inches)"
    z = AddCtl(7, 128, 90, 154, 122, u$, 0)
    z = AddCtl(1, 138, 112, 50, 16, "&Left:", 0)
    eL = AddCtl(3, 192, 108, 80, 21, FmtUnits$(pgML), 0)
    z = AddCtl(1, 138, 136, 50, 16, "&Right:", 0)
    eR = AddCtl(3, 192, 132, 80, 21, FmtUnits$(pgMR), 0)
    z = AddCtl(1, 138, 160, 50, 16, "&Top:", 0)
    eT = AddCtl(3, 192, 156, 80, 21, FmtUnits$(pgMT), 0)
    z = AddCtl(1, 138, 184, 50, 16, "&Bottom:", 0)
    eB = AddCtl(3, 192, 180, 80, 21, FmtUnits$(pgMB), 0)
    bOK = AddCtl(2, 182, 252, 76, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 264, 252, 76, 23, "Cancel", 2)
    bPr = AddCtl(2, 346, 252, 76, 23, "&Printer...", 20)
    den(bPr) = 0
    dlgFocus = dP
    Do
        psPaper = dv(dP) + 1
        psLand = (dv(rLa) <> 0)
        psML = ParseUnits(dt$(eL)): psMR = ParseUnits(dt$(eR))
        psMT = ParseUnits(dt$(eT)): psMB = ParseUnits(dt$(eB))
        r = DlgRun
        If r = 1 Then
            psPaper = dv(dP) + 1: psLand = (dv(rLa) <> 0)
            psML = ParseUnits(dt$(eL)): psMR = ParseUnits(dt$(eR))
            psMT = ParseUnits(dt$(eT)): psMB = ParseUnits(dt$(eB))
            If psLand Then
                pw = paperH(psPaper): ph = paperW(psPaper)
            Else
                pw = paperW(psPaper): ph = paperH(psPaper)
            End If
            If psML < 0 Or psMR < 0 Or psMT < 0 Or psMB < 0 Or pw - psML - psMR < 1440 Or ph - psMT - psMB < 1440 Then
                q = _MessageBox("Page Setup", "The margins are too large for this paper size. Please make them smaller.", "ok", "warning")
                _KeyClear
                r = 0
                RefreshMain
            End If
        End If
    Loop Until r = 1 Or r = 2
    DlgEnd
    If r <> 1 Then Exit Sub
    pgPaper = psPaper: pgLand = psLand
    pgML = psML: pgMR = psMR: pgMT = psMT: pgMB = psMB
    RecalcPage
    SaveSettings
    ComputeUI
    needLayout = -1: needRender = -1: wantCaret = -1
End Sub

' Miniature page drawn in the Page Setup dialog
Sub DrawPagePreview (x, y, w, h)
    If psPaper < 1 Or psPaper > 6 Then Exit Sub
    If psLand Then
        pw = paperH(psPaper): ph = paperW(psPaper)
    Else
        pw = paperW(psPaper): ph = paperH(psPaper)
    End If
    sc# = (w - 16) / pw
    If (h - 16) / ph < sc# Then sc# = (h - 16) / ph
    dwp = Int(pw * sc#): dhp = Int(ph * sc#)
    px = x + (w - dwp) \ 2: py = y + (h - dhp) \ 2
    Line (px + 3, py + 3)-(px + dwp + 2, py + dhp + 2), cShadow, BF
    Line (px, py)-(px + dwp - 1, py + dhp - 1), cWhite, BF
    Line (px, py)-(px + dwp - 1, py + dhp - 1), cBlack, B
    ml = Int(psML * sc#): mr = Int(psMR * sc#): mt = Int(psMT * sc#): mb = Int(psMB * sc#)
    x1 = px + ml: x2 = px + dwp - 1 - mr: y1 = py + mt: y2 = py + dhp - 1 - mb
    If x2 > x1 + 4 And y2 > y1 + 4 Then
        For yy = y1 + 1 To y2 - 1 Step 3
            ln2 = x2 - 1
            If ((yy - y1) \ 3) Mod 7 = 6 Then ln2 = x1 + (x2 - x1) \ 2
            Line (x1 + 1, yy)-(ln2, yy), _RGB32(160, 160, 160)
        Next
        For xx = x1 To x2 Step 2
            PSet (xx, y1), cShadow: PSet (xx, y2), cShadow
        Next
        For yy = y1 To y2 Step 2
            PSet (x1, yy), cShadow: PSet (x2, yy), cShadow
        Next
    End If
End Sub

Sub DrawPushButton (x, y, w, h, lab$, en, pressed)
    Line (x, y)-(x + w - 1, y + h - 1), cFace, BF
    If pressed Then
        Line (x, y)-(x + w - 1, y + h - 1), cDark, B
        Line (x + 1, y + 1)-(x + w - 2, y + h - 2), cShadow, B
        o = 1
    Else
        Bevel x, y, x + w - 1, y + h - 1, 1
        o = 0
    End If
    tw = TextW(StripAmp$(lab$))
    tx = x + (w - tw) \ 2 + o: ty = y + (h - uiFH) \ 2 + o
    If en Then
        TxtMn tx, ty, lab$, cBlack
    Else
        TxtMn tx + 1, ty + 1, lab$, cWhite
        TxtMn tx, ty, lab$, cShadow
    End If
End Sub

Sub RunPreview
    Dim pvImg(0 To 1) As Long, pvKey$(0 To 1)
    Dim lab$(1 To 7), bxs(1 To 7) As Long, bws(1 To 7) As Long, ben(1 To 7) As Long
    BuildPages
    If curCursor Then
        _MouseShow "DEFAULT"
        curCursor = 0
    End If
    pg = 0: two = 0: zoom = 0: sxo = 0: syo = 0
    prB = 0: done = 0: action = 0
    panning = 0: pmx = 0: pmy = 0: moved = 0
    Do
        _Limit 60
        If _Resize Then HandleResize
        ex = _Exit
        If ex <> 0 Then exitPending = -1: done = -1
        PollMouse
        ' --- geometry ---
        ay1 = menuH + 30: ah = sbY - ay1: aw = scrW
        pw96# = PageWTw / 15: ph96# = PageHTw / 15
        npg = 1
        If two <> 0 And zoom = 0 And pg + 1 < nPages Then npg = 2
        gap = 24
        zfit# = (aw - 40 - (npg - 1) * gap) / (npg * pw96#)
        If (ah - 30) / ph96# < zfit# Then zfit# = (ah - 30) / ph96#
        If zfit# < 0.05 Then zfit# = 0.05
        zmax# = 1
        If zmax# < zfit# Then zmax# = zfit#
        Select Case zoom
            Case 0: z# = zfit#
            Case 1: z# = (zfit# + zmax#) / 2
            Case Else: z# = zmax#
        End Select
        dwp = Int(pw96# * z#): dhp = Int(ph96# * z#)
        totW = npg * dwp + (npg - 1) * gap: totH = dhp
        msx = totW + 40 - aw: If msx < 0 Then msx = 0
        msy = totH + 30 - ah: If msy < 0 Then msy = 0
        If sxo > msx Then sxo = msx
        If syo > msy Then syo = msy
        If sxo < 0 Then sxo = 0
        If syo < 0 Then syo = 0
        If msx = 0 Then x0 = (aw - totW) \ 2 Else x0 = 20 - sxo
        If msy = 0 Then y0 = ay1 + (ah - totH) \ 2 Else y0 = ay1 + 15 - syo
        ' --- toolbar buttons ---
        lab$(1) = "&Print...": lab$(2) = "&Next Page": lab$(3) = "Pre&v Page"
        If two Then lab$(4) = "&One Page" Else lab$(4) = "&Two Page"
        lab$(5) = "Zoom &In": lab$(6) = "Zoom &Out": lab$(7) = "&Close"
        ben(1) = -1: ben(2) = (pg + npg < nPages): ben(3) = (pg > 0)
        ben(4) = (nPages > 1 And zoom = 0): ben(5) = (zoom < 2): ben(6) = (zoom > 0): ben(7) = -1
        bxx = 6
        For i = 1 To 7
            bws(i) = TextW(StripAmp$(lab$(i))) + 22
            If bws(i) < 74 Then bws(i) = 74
            bxs(i) = bxx: bxx = bxx + bws(i) + 4
        Next
        byy = menuH + 4
        overB = 0
        If my >= byy And my < byy + 22 Then
            For i = 1 To 7
                If mx >= bxs(i) And mx < bxs(i) + bws(i) Then overB = i
            Next
        End If
        ' --- mouse ---
        If mWheel <> 0 Then
            If msy > 0 Then
                syo = syo + mWheel * 60
            ElseIf mWheel > 0 Then
                If pg + 1 < nPages Then pg = pg + 1
            Else
                If pg > 0 Then pg = pg - 1
            End If
        End If
        If prB > 0 Then
            If mb1 = 0 Then
                If overB = prB And ben(prB) <> 0 Then action = prB
                prB = 0
            End If
        ElseIf panning Then
            If mb1 Then
                If Abs(mx - pmx) > 3 Or Abs(my - pmy) > 3 Then moved = -1
                If moved Then
                    sxo = sxo - (mx - pmx): syo = syo - (my - pmy)
                    pmx = mx: pmy = my
                End If
            Else
                panning = 0
                If moved = 0 Then
                    ' a click on the page zooms in, or back out at full size
                    If zoom < 2 Then
                        fx# = (mx - x0) / totW: fy# = (my - y0) / totH
                        zoom = zoom + 1
                        cx1 = mx: cy1 = my
                        action = 100
                    Else
                        zoom = 0: sxo = 0: syo = 0
                    End If
                End If
            End If
        ElseIf mPress Then
            If overB > 0 Then
                prB = overB
            ElseIf my >= ay1 And my < sbY Then
                If mx >= x0 And mx < x0 + totW And my >= y0 And my < y0 + totH Then
                    panning = -1: pmx = mx: pmy = my: moved = 0
                End If
            End If
        End If
        ' --- keys ---
        k = _KeyHit
        Do While k <> 0
            If k > 0 And k < 100000 Then
                ctrl = _KeyDown(100305) Or _KeyDown(100306)
                L = AltLetter(k)
                Select Case k
                    Case 27: action = 7
                    Case 18688: action = 3
                    Case 20736: action = 2
                    Case 18176: pg = 0
                    Case 20224: pg = nPages - 1
                    Case 18432: syo = syo - 40
                    Case 20480: syo = syo + 40
                    Case 19200: If msx > 0 Then sxo = sxo - 40 Else action = 3
                    Case 19712: If msx > 0 Then sxo = sxo + 40 Else action = 2
                    Case 13: action = 7
                    Case Else
                        If ctrl <> 0 And (k = 16 Or L = 80) Then
                            action = 1
                        ElseIf L > 0 Then
                            For i = 1 To 7
                                q = InStr(lab$(i), "&")
                                If q > 0 Then
                                    If UCase$(Mid$(lab$(i), q + 1, 1)) = Chr$(L) And ben(i) <> 0 Then action = i
                                End If
                            Next
                        End If
                End Select
            End If
            k = _KeyHit
        Loop
        ' --- actions ---
        Select Case action
            Case 1: done = 1
            Case 2
                If pg + 1 < nPages Then pg = pg + 1: syo = 0
            Case 3
                If pg > 0 Then pg = pg - 1: syo = 0
            Case 4
                If nPages > 1 Then two = Not two
            Case 5
                If zoom < 2 Then zoom = zoom + 1
            Case 6
                If zoom > 0 Then zoom = zoom - 1
                If zoom = 0 Then sxo = 0: syo = 0
            Case 7: done = -1
            Case 100
                ' keep the clicked spot under the mouse after zooming in
                Select Case zoom
                    Case 1: zz# = (zfit# + zmax#) / 2
                    Case Else: zz# = zmax#
                End Select
                nTotW = Int(pw96# * zz#): nTotH = Int(ph96# * zz#)
                sxo = Int(fx# * nTotW) - (cx1 - 20)
                syo = Int(fy# * nTotH) - (cy1 - ay1 - 15)
        End Select
        action = 0
        If pg > nPages - 1 Then pg = nPages - 1
        If pg < 0 Then pg = 0
        If done Then Exit Do
        ' --- draw ---
        _Dest scrImg
        Line (0, 0)-(scrW - 1, scrH - 1), cFace, BF
        DrawMenuBar 0, 0
        Line (0, menuH)-(scrW - 1, menuH), cShadow
        Line (0, menuH + 1)-(scrW - 1, menuH + 1), cWhite
        For i = 1 To 7
            DrawPushButton bxs(i), byy, bws(i), 22, lab$(i), ben(i), (prB = i And overB = i)
        Next
        Line (0, ay1)-(scrW - 1, sbY - 1), cShadow, BF
        For i = 0 To npg - 1
            p = pg + i
            pk$ = NumS$(p) + "," + NumS$(dwp) + "," + NumS$(dhp) + "," + NumS$(Abs(pgLand))
            If pvKey$(i) <> pk$ Then
                If pvImg(i) <> 0 Then _FreeImage pvImg(i)
                full = PageImage(p)
                pvImg(i) = ScaleImage(full, dwp, dhp)
                _FreeImage full
                pvKey$(i) = pk$
                _Dest scrImg
            End If
            px = x0 + i * (dwp + gap)
            Line (px + 4, y0 + 4)-(px + dwp + 3, y0 + dhp + 3), cBlack, BF
            _PutImage (px, y0), pvImg(i), scrImg
            Line (px - 1, y0 - 1)-(px + dwp, y0 + dhp), cBlack, B
        Next
        If npg = 2 Then
            statusMsg$ = "Pages " + NumS$(pg + 1) + "-" + NumS$(pg + 2) + " of " + NumS$(nPages)
        Else
            statusMsg$ = "Page " + NumS$(pg + 1) + " of " + NumS$(nPages)
        End If
        If showSB Then DrawStatus
        Present
    Loop
    For i = 0 To 1
        If pvImg(i) <> 0 Then _FreeImage pvImg(i)
    Next
    statusMsg$ = ""
    needRender = -1
    _KeyClear
    If done = 1 Then DlgPrint
End Sub

'=====================================================================
'  WINDOWS 2000 TITLE BAR AND WINDOW FRAME
'  The real window has no Windows frame; InkPad draws its own border,
'  caption and buttons, and moves / sizes the window itself.
'=====================================================================
Sub ApplyFrame
    If isWin = 0 Then Exit Sub
    If hwnd = 0 Then hwnd = _WindowHandle
    If hwnd = 0 Then Exit Sub
    r = GetWindowRect(hwnd, _Offset(rcWin))
    x = rcWin.rl: y = rcWin.rt: w = rcWin.rr - rcWin.rl: h = rcWin.rb - rcWin.rt
    st = GetWindowLongA(hwnd, -16)
    st = st And Not (&HC00000 Or &H40000)
    r = SetWindowLongA(hwnd, -16, st)
    useFrame = -1: isMax = 0
    SetWinSize w, h
    tgtX = x: tgtY = y: tgtW = winW: tgtH = winH
    r = SetWindowPos(hwnd, 0, x, y, winW, winH, &H34)
    repairUntil = Timer(.001) + 1.5
End Sub

Sub RemoveFrame
    If useFrame = 0 Then Exit Sub
    If isMax Then DoRestoreWin
    st = GetWindowLongA(hwnd, -16)
    st = st Or &HC00000 Or &H40000
    r = SetWindowLongA(hwnd, -16, st)
    useFrame = 0: isMax = 0
    repairUntil = 0
    SetWinSize winW, winH
    r = SetWindowPos(hwnd, 0, 0, 0, 0, 0, &H27)
End Sub

Sub MoveWin (x, y, w, h)
    If hwnd = 0 Then Exit Sub
    tgtX = x: tgtY = y: tgtW = w: tgtH = h
    r = SetWindowPos(hwnd, 0, x, y, w, h, &H14)
    repairUntil = Timer(.001) + 1.5
End Sub

Sub WorkArea (x, y, w, h)
    Dim hm As _Offset
    ok = 0
    hm = MonitorFromWindow(hwnd, 2)
    monI.cb = 40
    If hm <> 0 Then ok = GetMonitorInfoA(hm, _Offset(monI))
    If ok <> 0 Then
        x = monI.wl: y = monI.wt: w = monI.wr - monI.wl: h = monI.wbt - monI.wt
    Else
        x = 0: y = 0: w = _DesktopWidth: h = _DesktopHeight - 40
    End If
End Sub

Sub DoMaximize
    If useFrame = 0 Or isMax <> 0 Then Exit Sub
    r = GetWindowRect(hwnd, _Offset(rcWin))
    normX = rcWin.rl: normY = rcWin.rt: normW = winW: normH = winH
    If snapped Then
        normW = preSnapW: normH = preSnapH
        snapped = 0
    End If
    WorkArea wx, wy, ww, wh
    isMax = -1
    SetWinSize ww, wh
    MoveWin wx, wy, ww, wh
End Sub

Sub DoRestoreWin
    If isMax = 0 Then Exit Sub
    isMax = 0
    If normW < 400 Then normW = 820
    If normH < 300 Then normH = 640
    SetWinSize normW, normH
    MoveWin normX, normY, normW, normH
End Sub

Sub DoMinimize
    If hwnd <> 0 Then r = ShowWindow(hwnd, 6)
End Sub

Sub ToggleMax
    If isMax Then DoRestoreWin Else DoMaximize
End Sub

Sub OpenSysMenu
    ctxX = 0: ctxY = 0
    OpenMenu 8, 0
End Sub

' Applies the frame once the window exists, and keeps a maximised window
' exactly on the work area (QB64 can nudge it after a size change).
Sub FrameUpkeep
    If isWin = 0 Then Exit Sub
    If hwnd = 0 Then hwnd = _WindowHandle
    If hwnd = 0 Then Exit Sub
    If wantFrame <> 0 And useFrame = 0 Then
        ApplyFrame
        If startMax Then
            startMax = 0
            DoMaximize
        End If
    End If
    If openMaxPending Then
        ' "Open maximised": fill the screen once the window is up
        If wantFrame = 0 Then
            openMaxPending = 0
            r = ShowWindow(hwnd, 3)
        ElseIf useFrame <> 0 Then
            openMaxPending = 0
            If isMax = 0 Then DoMaximize
        End If
    End If
    If useFrame = 0 Or fmDrag <> 0 Then Exit Sub
    t# = Timer(.001)
    If isMax = 0 And t# > repairUntil Then Exit Sub
    If t# - repairT < 0.25 And t# >= repairT Then Exit Sub
    repairT = t#
    If IsIconic(hwnd) <> 0 Then Exit Sub
    r = GetWindowRect(hwnd, _Offset(rcWin))
    If rcWin.rl <> tgtX Or rcWin.rt <> tgtY Or rcWin.rr - rcWin.rl <> tgtW Or rcWin.rb - rcWin.rt <> tgtH Then
        If tgtW = winW And tgtH = winH Then r = SetWindowPos(hwnd, 0, tgtX, tgtY, tgtW, tgtH, &H14)
    End If
End Sub

Sub CaptionGeom (closeX, maxX, minX, btnY)
    closeX = winW - fw - 2 - 16
    maxX = closeX - 2 - 16
    minX = maxX - 16
    btnY = fw + 2
End Sub

' 0 = client, 1 caption, 2 minimise, 3 maximise/restore, 4 close,
' 5 window icon, 6 inert frame, 100 + edge bits (1 L, 2 R, 4 T, 8 B)
Function FrameHit (x, y)
    FrameHit = 0
    If useFrame = 0 Then Exit Function
    If x < 0 Or y < 0 Or x >= winW Or y >= winH Then Exit Function
    If isMax = 0 Then
        d = 0
        If x < fw Then d = d Or 1
        If x >= winW - fw Then d = d Or 2
        If y < fw Then d = d Or 4
        If y >= winH - fw Then d = d Or 8
        If d <> 0 Then
            If (d And 3) <> 0 Then
                If y < 16 Then d = d Or 4
                If y >= winH - 16 Then d = d Or 8
            End If
            If (d And 12) <> 0 Then
                If x < 16 Then d = d Or 1
                If x >= winW - 16 Then d = d Or 2
            End If
            FrameHit = 100 + d: Exit Function
        End If
        If showSB <> 0 And x >= winW - fw - 14 And y >= winH - fw - 14 Then FrameHit = 110: Exit Function
    End If
    If y >= fw And y < fw + capH Then
        CaptionGeom cbx0, mbx0, nbx0, byy0
        If y >= byy0 And y < byy0 + 14 Then
            If x >= cbx0 And x < cbx0 + 16 Then FrameHit = 4: Exit Function
            If x >= mbx0 And x < mbx0 + 16 Then FrameHit = 3: Exit Function
            If x >= nbx0 And x < nbx0 + 16 Then FrameHit = 2: Exit Function
        End If
        If x >= fw And x < fw + 20 Then FrameHit = 5: Exit Function
        FrameHit = 1: Exit Function
    End If
    If y < cliY Then FrameHit = 6
End Function

Sub SetCursor (want)
    If want = curCursor Then Exit Sub
    curCursor = want
    Select Case want
        Case 1: _MouseShow "TEXT"
        Case 2: _MouseShow "HORIZONTAL"
        Case 3: _MouseShow "VERTICAL"
        Case 4: _MouseShow "TOPLEFT_BOTTOMRIGHT"
        Case 5: _MouseShow "TOPRIGHT_BOTTOMLEFT"
        Case Else: _MouseShow "DEFAULT"
    End Select
End Sub

Function FrameMouse
    FrameMouse = 0
    If useFrame = 0 Then Exit Function
    dn0 = (GetAsyncKeyState(1) < 0) Or (mb1 <> 0)
    If fmDrag > 0 Then
        FrameMouse = -1
        Select Case fmDrag
            Case 1
                If dn0 Then
                    r = GetCursorPos(_Offset(ptCur))
                    lastPX = ptCur.px: lastPY = ptCur.py
                    If dragMoved = 0 Then
                        If Abs(ptCur.px - fmCX) > 4 Or Abs(ptCur.py - fmCY) > 4 Then
                            dragMoved = -1
                            If isMax <> 0 Or snapped <> 0 Then
                                ' dragging a maximised / snapped window restores its size
                                If isMax Then
                                    rw = normW: rh = normH
                                Else
                                    rw = preSnapW: rh = preSnapH
                                End If
                                If rw < 400 Then rw = 820
                                If rh < 300 Then rh = 640
                                fx# = fmOffX / winW
                                isMax = 0: snapped = 0
                                SetWinSize rw, rh
                                fmOffX = Int(fx# * winW)
                                fmOffY = fmOffY + fw
                            End If
                        End If
                    End If
                    If dragMoved Then
                        nx = ptCur.px - fmOffX: ny = ptCur.py - fmOffY
                        If nx <> tgtX Or ny <> tgtY Then MoveWin nx, ny, winW, winH
                        snapZone = SnapZoneAt(ptCur.px, ptCur.py)
                        statusMsg$ = SnapHint$(snapZone)
                    End If
                Else
                    fmDrag = 0
                    If dragMoved <> 0 And snapZone <> 0 Then ApplySnap snapZone, lastPX, lastPY
                    snapZone = 0: statusMsg$ = ""
                End If
            Case 2
                If dn0 Then
                    r = GetCursorPos(_Offset(ptCur))
                    ddx = ptCur.px - fmCX: ddy = ptCur.py - fmCY
                    nx = fmSX: ny = fmSY: nw = fmSW: nh = fmSH
                    If (fmDir And 1) <> 0 Then nx = fmSX + ddx: nw = fmSW - ddx
                    If (fmDir And 2) <> 0 Then nw = fmSW + ddx
                    If (fmDir And 4) <> 0 Then ny = fmSY + ddy: nh = fmSH - ddy
                    If (fmDir And 8) <> 0 Then nh = fmSH + ddy
                    If nw < 400 Then
                        If (fmDir And 1) <> 0 Then nx = nx - (400 - nw)
                        nw = 400
                    End If
                    If nh < 300 Then
                        If (fmDir And 4) <> 0 Then ny = ny - (300 - nh)
                        nh = 300
                    End If
                    If nw <> winW Or nh <> winH Or nx <> tgtX Or ny <> tgtY Then
                        SetWinSize nw, nh
                        MoveWin nx, ny, nw, nh
                    End If
                Else
                    fmDrag = 0
                End If
            Case 3
                If dn0 = 0 Then
                    If FrameHit(rmx, rmy) = fmBtn Then
                        Select Case fmBtn
                            Case 2: DoMinimize
                            Case 3: ToggleMax
                            Case 4: exitPending = -1
                        End Select
                    End If
                    fmDrag = 0: fmBtn = 0
                End If
            Case Else
                fmDrag = 0
        End Select
        Exit Function
    End If
    If dragSel <> 0 Or rulerDrag <> 0 Or sbDrag <> 0 Or pressBtn <> 0 Or picDrag <> 0 Then Exit Function
    h = FrameHit(rmx, rmy)
    If h = 0 Then Exit Function
    FrameMouse = -1
    hoverBtn = 0: statusMsg$ = ""
    want = 0
    If h >= 100 Then
        Select Case h - 100
            Case 1, 2: want = 2
            Case 4, 8: want = 3
            Case 5, 10: want = 4
            Case 6, 9: want = 5
        End Select
    End If
    SetCursor want
    If mPress Then
        Select Case h
            Case 1
                t# = Timer(.001)
                If t# - capClickT < 0.45 And t# >= capClickT Then
                    capClickT = 0
                    ToggleMax
                Else
                    capClickT = t#
                    r = GetCursorPos(_Offset(ptCur))
                    r = GetWindowRect(hwnd, _Offset(rcWin))
                    fmOffX = ptCur.px - rcWin.rl: fmOffY = ptCur.py - rcWin.rt
                    fmCX = ptCur.px: fmCY = ptCur.py
                    fmSX = rcWin.rl: fmSY = rcWin.rt
                    tgtX = rcWin.rl: tgtY = rcWin.rt
                    dragMoved = 0: snapZone = 0
                    fmDrag = 1
                End If
            Case 2, 3, 4
                fmDrag = 3: fmBtn = h
            Case 5
                OpenSysMenu
            Case Is >= 100
                r = GetCursorPos(_Offset(ptCur))
                r = GetWindowRect(hwnd, _Offset(rcWin))
                fmCX = ptCur.px: fmCY = ptCur.py
                fmSX = rcWin.rl: fmSY = rcWin.rt: fmSW = winW: fmSH = winH
                tgtX = fmSX: tgtY = fmSY
                fmDir = h - 100: fmDrag = 2
        End Select
    ElseIf mPress2 <> 0 And (h = 1 Or h = 5) Then
        OpenSysMenu
    End If
End Function

Sub CapButton (x, y, kind, pressed)
    Line (x, y)-(x + 15, y + 13), cFace, BF
    If pressed Then
        Line (x, y)-(x + 14, y), cDark
        Line (x, y)-(x, y + 12), cDark
        Line (x + 1, y + 1)-(x + 13, y + 1), cShadow
        Line (x + 1, y + 1)-(x + 1, y + 11), cShadow
        Line (x, y + 13)-(x + 15, y + 13), cWhite
        Line (x + 15, y)-(x + 15, y + 13), cWhite
        o = 1
    Else
        Bevel x, y, x + 15, y + 13, 1
        o = 0
    End If
    gx = x + o: gy = y + o
    Select Case kind
        Case 1
            Line (gx + 4, gy + 9)-(gx + 9, gy + 10), cBlack, BF
        Case 2
            Line (gx + 3, gy + 2)-(gx + 11, gy + 10), cBlack, B
            Line (gx + 3, gy + 3)-(gx + 11, gy + 3), cBlack
        Case 3
            Line (gx + 5, gy + 1)-(gx + 11, gy + 6), cBlack, B
            Line (gx + 5, gy + 2)-(gx + 11, gy + 2), cBlack
            Line (gx + 3, gy + 4)-(gx + 9, gy + 10), cFace, BF
            Line (gx + 3, gy + 4)-(gx + 9, gy + 10), cBlack, B
            Line (gx + 3, gy + 5)-(gx + 9, gy + 5), cBlack
        Case 4
            Line (gx + 4, gy + 3)-(gx + 10, gy + 9), cBlack
            Line (gx + 5, gy + 3)-(gx + 11, gy + 9), cBlack
            Line (gx + 10, gy + 3)-(gx + 4, gy + 9), cBlack
            Line (gx + 11, gy + 3)-(gx + 5, gy + 9), cBlack
    End Select
End Sub

Sub DrawFrame
    Dim tc As _Unsigned Long
    _Dest winImg
    Line (0, 0)-(winW - 1, cliY - 1), cFace, BF
    If fw > 0 Then
        Line (0, 0)-(fw - 1, winH - 1), cFace, BF
        Line (winW - fw, 0)-(winW - 1, winH - 1), cFace, BF
        Line (0, winH - fw)-(winW - 1, winH - 1), cFace, BF
        Bevel 0, 0, winW - 1, winH - 1, 1
    End If
    If _WindowHasFocus Then
        r1 = 10: g1 = 36: b1 = 106: r2 = 166: g2 = 202: b2 = 240
        tc = cWhite
    Else
        r1 = 128: g1 = 128: b1 = 128: r2 = 192: g2 = 192: b2 = 192
        tc = _RGB32(212, 208, 200)
    End If
    x1 = fw: x2 = winW - fw - 1: y1 = fw: y2 = fw + capH - 1
    span = x2 - x1 + 1
    For gx = x1 To x2
        t# = (gx - x1) / span
        Line (gx, y1)-(gx, y2), _RGB32(r1 + (r2 - r1) * t#, g1 + (g2 - g1) * t#, b1 + (b2 - b1) * t#)
    Next
    _PutImage (x1 + 2, y1 + 1), iconImg(1), winImg
    CaptionGeom cbx0, mbx0, nbx0, byy0
    _Font uiBold, winImg
    _PrintMode _KeepBackground , winImg
    t$ = DocName$ + " - " + APPNAME
    room = nbx0 - (x1 + 22) - 6
    If _PrintWidth(t$, winImg) > room Then
        Do While Len(t$) > 1 And _PrintWidth(t$ + "...", winImg) > room
            t$ = Left$(t$, Len(t$) - 1)
        Loop
        t$ = t$ + "..."
    End If
    Color tc
    _PrintString (x1 + 22, y1 + (capH - uiFH) \ 2), t$
    hitNow = FrameHit(rmx, rmy)
    CapButton nbx0, byy0, 1, (fmDrag = 3 And fmBtn = 2 And hitNow = 2)
    If isMax Then kmax = 3 Else kmax = 2
    CapButton mbx0, byy0, kmax, (fmDrag = 3 And fmBtn = 3 And hitNow = 3)
    CapButton cbx0, byy0, 4, (fmDrag = 3 And fmBtn = 4 And hitNow = 4)
End Sub

'=====================================================================
'  SNAPPING (Windows 7/10/11 style, done by InkPad itself because the
'  window has no Windows frame for Windows to snap)
'  zones: 1 left half, 2 right half, 3 maximise,
'         4 top-left, 5 top-right, 6 bottom-left, 7 bottom-right
'=====================================================================
Function MonAt (px, py)
    Dim hm As _Offset
    MonAt = 0
    rcTmp.rl = px: rcTmp.rt = py: rcTmp.rr = px + 1: rcTmp.rb = py + 1
    hm = MonitorFromRect(_Offset(rcTmp), 2)
    If hm = 0 Then Exit Function
    monI.cb = 40
    If GetMonitorInfoA(hm, _Offset(monI)) <> 0 Then MonAt = -1
End Function

Function SnapZoneAt (px, py)
    SnapZoneAt = 0
    If MonAt(px, py) = 0 Then Exit Function
    z = 0
    If px <= monI.ml Then z = 1
    If px >= monI.mr - 1 Then z = 2
    If z = 0 And py <= monI.mt Then z = 3
    If z = 1 Then
        If py < monI.mt + 40 Then z = 4
        If py > monI.mbt - 40 Then z = 6
    ElseIf z = 2 Then
        If py < monI.mt + 40 Then z = 5
        If py > monI.mbt - 40 Then z = 7
    ElseIf z = 3 Then
        If px < monI.ml + 40 Then z = 4
        If px > monI.mr - 40 Then z = 5
    End If
    SnapZoneAt = z
End Function

Function SnapHint$ (z)
    Select Case z
        Case 1: SnapHint$ = "Release to snap to the left half of the screen."
        Case 2: SnapHint$ = "Release to snap to the right half of the screen."
        Case 3: SnapHint$ = "Release to maximize."
        Case 4: SnapHint$ = "Release to snap to the top-left quarter of the screen."
        Case 5: SnapHint$ = "Release to snap to the top-right quarter of the screen."
        Case 6: SnapHint$ = "Release to snap to the bottom-left quarter of the screen."
        Case 7: SnapHint$ = "Release to snap to the bottom-right quarter of the screen."
        Case Else: SnapHint$ = ""
    End Select
End Function

Sub ApplySnap (z, px, py)
    If useFrame = 0 Or z = 0 Then Exit Sub
    If MonAt(px, py) = 0 Then Exit Sub
    wx = monI.wl: wy = monI.wt: ww = monI.wr - monI.wl: wh = monI.wbt - monI.wt
    If z = 3 Then
        normX = fmSX: normY = fmSY: normW = winW: normH = winH
        If snapped Then
            normW = preSnapW: normH = preSnapH
            snapped = 0
        End If
        isMax = -1
        SetWinSize ww, wh
        MoveWin wx, wy, ww, wh
        Exit Sub
    End If
    If snapped = 0 Then preSnapW = winW: preSnapH = winH
    w2 = ww \ 2: h2 = wh \ 2
    Select Case z
        Case 1: nx = wx: ny = wy: nw = w2: nh = wh
        Case 2: nx = wx + w2: ny = wy: nw = ww - w2: nh = wh
        Case 4: nx = wx: ny = wy: nw = w2: nh = h2
        Case 5: nx = wx + w2: ny = wy: nw = ww - w2: nh = h2
        Case 6: nx = wx: ny = wy + h2: nw = w2: nh = wh - h2
        Case 7: nx = wx + w2: ny = wy + h2: nw = ww - w2: nh = wh - h2
    End Select
    snapped = -1: isMax = 0
    SetWinSize nw, nh
    MoveWin nx, ny, winW, winH
End Sub

' Win+arrow keys
Sub KeySnap (d)
    If useFrame = 0 Then Exit Sub
    r = GetWindowRect(hwnd, _Offset(rcWin))
    cx = (rcWin.rl + rcWin.rr) \ 2: cy = (rcWin.rt + rcWin.rb) \ 2
    Select Case d
        Case 1, 2
            If isMax Then DoRestoreWin
            fmSX = rcWin.rl: fmSY = rcWin.rt
            ApplySnap d, cx, cy
        Case 3
            DoMaximize
        Case 4
            If isMax Then
                DoRestoreWin
            ElseIf snapped Then
                snapped = 0
                SetWinSize preSnapW, preSnapH
                nx = cx - winW \ 2: ny = cy - winH \ 2
                If MonAt(cx, cy) Then
                    If ny < monI.wt Then ny = monI.wt
                    If nx < monI.wl Then nx = monI.wl
                End If
                MoveWin nx, ny, winW, winH
            Else
                DoMinimize
            End If
    End Select
End Sub

'=====================================================================
'  TAB STOPS
'  Each paragraph mark holds a tab-set id; the sets themselves (sorted
'  positions in twips, 4 bytes each) are kept once in tabSet$().
'=====================================================================
Function TabIntern (t$)
    TabIntern = 0
    If t$ = "" Then Exit Function
    For i = 1 To nTabSet
        If tabSet$(i) = t$ Then TabIntern = i: Exit Function
    Next
    nTabSet = nTabSet + 1
    If nTabSet > UBound(tabSet$) Then ReDim _Preserve tabSet$(0 To UBound(tabSet$) * 2)
    tabSet$(nTabSet) = t$
    TabIntern = nTabSet
End Function

Function TabList$ (tb)
    TabList$ = ""
    If tb > 0 And tb <= nTabSet Then TabList$ = tabSet$(tb)
End Function

' Adds a stop (twips), keeping the list sorted and without duplicates
Function TabAdd$ (t$, tw)
    n = Len(t$) \ 4
    TabAdd$ = t$
    For i = 1 To n
        If Abs(CVL(Mid$(t$, i * 4 - 3, 4)) - tw) <= 7 Then Exit Function
    Next
    If n >= 32 Then Exit Function
    acc$ = "": ins = 0
    For i = 1 To n
        v = CVL(Mid$(t$, i * 4 - 3, 4))
        If ins = 0 And tw < v Then
            acc$ = acc$ + MKL$(tw)
            ins = -1
        End If
        acc$ = acc$ + MKL$(v)
    Next
    If ins = 0 Then acc$ = acc$ + MKL$(tw)
    TabAdd$ = acc$
End Function

' Removes the stop nearest tw (within 1/100 inch-ish)
Function TabRemove$ (t$, tw)
    acc$ = ""
    For i = 1 To Len(t$) \ 4
        v = CVL(Mid$(t$, i * 4 - 3, 4))
        If Abs(v - tw) > 7 Then acc$ = acc$ + MKL$(v)
    Next
    TabRemove$ = acc$
End Function

' Loads the tab stops of a paragraph (in pixels at the current scale)
Sub SetParaTabs (tb)
    If tb = curTb And gScale = curTbScale Then Exit Sub
    curTb = tb: curTbScale = gScale
    nCurTab = 0
    t$ = TabList$(tb)
    For i = 1 To Len(t$) \ 4
        If nCurTab < 32 Then
            nCurTab = nCurTab + 1
            curTabPx(nCurTab) = CVL(Mid$(t$, i * 4 - 3, 4)) * gScale \ 15
        End If
    Next
End Sub

' Gives every selected paragraph this set of tab stops
Sub SetSelTabs (t$)
    id = TabIntern(t$)
    SelParaRange pe1, pe2
    For k = pe1 To pe2
        If Doc(k).c = 13 Then Doc(k).tb = id
    Next
    curTb = -1
    needLayout = -1: needRender = -1: modified = -1: docTextOK = 0
End Sub

Sub FillTabList (i, t$)
    n = Len(t$) \ 4
    For j = 1 To n
        dl$(i, j - 1) = FmtUnits$(CVL(Mid$(t$, j * 4 - 3, 4)))
    Next
    dn(i) = n
    If dv(i) > n - 1 Then dv(i) = n - 1
    If dv(i) < 0 Then dv(i) = 0
    ListClamp i
End Sub

Sub DlgTabs
    pe = ParaEnd(caret)
    tlist$ = TabList$(Doc(pe).tb)
    DlgBegin "Tabs", 304, 250
    z = AddCtl(1, 8, 8, 180, 16, "&Tab stop position:", 0)
    eP = AddCtl(3, 8, 26, 184, 21, "", 0)
    lT = AddCtl(6, 8, 48, 184, 168, "", 0)
    bOK = AddCtl(2, 204, 26, 88, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 204, 54, 88, 23, "Cancel", 2)
    bSet = AddCtl(2, 204, 102, 88, 23, "&Set", 10)
    bClr = AddCtl(2, 204, 130, 88, 23, "&Clear", 11)
    bAll = AddCtl(2, 204, 158, 88, 23, "Clear &All", 12)
    FillTabList lT, tlist$
    If dn(lT) > 0 Then dt$(eP) = dl$(lT, 0): dcar(eP) = Len(dt$(eP))
    dlgFocus = eP
    Do
        den(bSet) = (dt$(eP) <> "")
        den(bClr) = (Len(tlist$) > 0)
        den(bAll) = (Len(tlist$) > 0)
        r = DlgRun
        Select Case r
            Case 10
                tw = ParseUnits(dt$(eP))
                If tw > 0 And tw < 31680 Then
                    If Len(tlist$) \ 4 < 32 Then
                        tlist$ = TabAdd$(tlist$, tw)
                        FillTabList lT, tlist$
                        For j = 1 To Len(tlist$) \ 4
                            If Abs(CVL(Mid$(tlist$, j * 4 - 3, 4)) - tw) <= 7 Then dv(lT) = j - 1
                        Next
                        ListEnsure lT
                    Else
                        q = _MessageBox("Tabs", "A paragraph can have up to 32 tab stops.", "ok", "info")
                        _KeyClear
                        RefreshMain
                    End If
                    dall(eP) = -1
                Else
                    q = _MessageBox("Tabs", "Please enter a tab stop position greater than zero.", "ok", "warning")
                    _KeyClear
                    RefreshMain
                End If
            Case 11
                If Len(tlist$) > 0 Then
                    tw = -1
                    If dt$(eP) <> "" Then tw = ParseUnits(dt$(eP))
                    before = Len(tlist$)
                    If tw > 0 Then tlist$ = TabRemove$(tlist$, tw)
                    If Len(tlist$) = before And dv(lT) >= 0 And dv(lT) < dn(lT) Then
                        tlist$ = TabRemove$(tlist$, CVL(Mid$(tlist$, dv(lT) * 4 + 1, 4)))
                    End If
                    FillTabList lT, tlist$
                    If dn(lT) > 0 Then dt$(eP) = dl$(lT, dv(lT)) Else dt$(eP) = ""
                    dcar(eP) = Len(dt$(eP)): dall(eP) = -1
                End If
            Case 12
                tlist$ = ""
                FillTabList lT, tlist$
                dt$(eP) = "": dcar(eP) = 0
            Case 1000 + lT
                If dv(lT) >= 0 And dv(lT) < dn(lT) Then
                    dt$(eP) = dl$(lT, dv(lT)): dcar(eP) = Len(dt$(eP)): dall(eP) = -1
                End If
        End Select
    Loop Until r = 1 Or r = 2
    DlgEnd
    If r <> 1 Then Exit Sub
    BeginEdit 0
    SetSelTabs tlist$
    AfterEdit
End Sub

'=====================================================================
'  PICTURES
'  A picture is a character with code 1. Its picture number is kept in
'  .tb, and its displayed width / height in twips in .li / .ri.
'  picFmt: 0 none kept, 1 PNG, 2 JPEG, 3 DIB (bitmap without file header)
'=====================================================================
Sub ResetPics
    For i = 1 To nPic
        If picImg(i) < -1 Then _FreeImage picImg(i)
        If picCImg(i) < -1 Then _FreeImage picCImg(i)
        picImg(i) = 0: picCImg(i) = 0: picData$(i) = ""
    Next
    nPic = 0
    clipRich$ = "": clipPlain$ = ""
    selPicK = -1: picDrag = 0
End Sub

Function AddPic (img, d$, fmt)
    AddPic = 0
    If nPic >= MAXPIC Then
        r = _MessageBox(APPNAME, "This document already has the most pictures InkPad can hold.", "ok", "warning")
        _FreeImage img
        Exit Function
    End If
    nPic = nPic + 1
    picImg(nPic) = img
    picPW(nPic) = _Width(img): picPH(nPic) = _Height(img)
    picData$(nPic) = d$: picFmt(nPic) = fmt
    picCImg(nPic) = 0: picCW(nPic) = 0: picCH(nPic) = 0
    AddPic = nPic
End Function

' Width and height (twips) for a new picture, shrunk to fit the page
Sub PicFitSize (id, wtw, htw)
    wtw = picPW(id) * 15: htw = picPH(id) * 15
    mw = rulerWrap * 15: mh = PageTextH * 15
    If wtw > mw Then
        htw = htw * mw \ wtw: wtw = mw
    End If
    If htw > mh Then
        wtw = wtw * mh \ htw: htw = mh
    End If
    If wtw < 15 Then wtw = 15
    If htw < 15 Then htw = 15
    If wtw > 31000 Then wtw = 31000
    If htw > 31000 Then htw = 31000
End Sub

Sub InsertPicture (id)
    PicFitSize id, wtw, htw
    BeginEdit 0
    If caret <> anchor Then DeleteSel
    MakeRoom caret, 1
    SetCharRec caret, 1
    Doc(caret).tb = id: Doc(caret).li = wtw: Doc(caret).ri = htw
    anchor = caret: caret = caret + 1: caretEOL = 0: stickyX = -1
    AfterEdit
End Sub

Sub CmdInsertPicture
    f$ = _OpenFileDialog$("Insert Picture", "", "*.png|*.jpg|*.jpeg|*.bmp|*.gif|*.tga|*.pcx|*.psd", "Pictures", 0)
    _KeyClear
    If f$ = "" Then Exit Sub
    img = _LoadImage(f$, 32)
    If img >= -1 Then
        r = _MessageBox(APPNAME, "InkPad could not read that picture.", "ok", "warning")
        _KeyClear
        Exit Sub
    End If
    ff = FreeFile
    Open f$ For Binary As #ff
    d$ = Space$(LOF(ff))
    If Len(d$) > 0 Then Get #ff, 1, d$
    Close #ff
    fmt = 0
    If Left$(d$, 4) = Chr$(137) + "PNG" Then
        fmt = 1
    ElseIf Left$(d$, 2) = Chr$(255) + Chr$(216) Then
        fmt = 2
    ElseIf Left$(d$, 2) = "BM" And Len(d$) > 54 Then
        fmt = 3: d$ = Mid$(d$, 15)
    Else
        d$ = ""
    End If
    id = AddPic(img, d$, fmt)
    If id > 0 Then InsertPicture id
End Sub

Function SelPic
    SelPic = -1
    a = MinL(caret, anchor): b = MaxL(caret, anchor)
    If b - a = 1 Then
        If Doc(a).c = 1 Then SelPic = a
    End If
End Function

Sub DrawPicture (img, id, x, y, w, h)
    If id < 1 Or id > nPic Then
        Line (x, y)-(x + w - 1, y + h - 1), _RGB32(192, 192, 192), BF
        Exit Sub
    End If
    If picImg(id) >= -1 Then
        Line (x, y)-(x + w - 1, y + h - 1), _RGB32(192, 192, 192), BF
        Exit Sub
    End If
    If gScale = 1 Then
        If picCImg(id) = 0 Or picCW(id) <> w Or picCH(id) <> h Then
            If picCImg(id) < -1 Then _FreeImage picCImg(id)
            picCImg(id) = ScaleImage(picImg(id), w, h)
            picCW(id) = w: picCH(id) = h
        End If
        _PutImage (x, y), picCImg(id), img
    Else
        tmp = ScaleImage(picImg(id), w, h)
        _PutImage (x, y), tmp, img
        _FreeImage tmp
    End If
    _Dest img
End Sub

Sub DrawPicHandles (img, x, y, w, h)
    _Dest img
    Line (x, y)-(x + w - 1, y + h - 1), cBlack, B
    xm = x + w \ 2: ym = y + h \ 2: x2 = x + w - 1: y2 = y + h - 1
    PicHandle x, y: PicHandle xm, y: PicHandle x2, y
    PicHandle x, ym: PicHandle x2, ym
    PicHandle x, y2: PicHandle xm, y2: PicHandle x2, y2
End Sub

Sub PicHandle (x, y)
    Line (x - 3, y - 3)-(x + 3, y + 3), cBlack, BF
    Line (x - 2, y - 2)-(x + 2, y + 2), cWhite, B
End Sub

' Handle under the mouse for the selected picture: edge bits 1 L 2 R 4 T 8 B
Function PicHandleAt (x, y)
    PicHandleAt = 0
    If selPicK < 0 Then Exit Function
    If SelPic <> selPicK Then Exit Function
    vx = x - viewL: vy = y - viewT
    x1 = selPicX: x2 = selPicX + selPicW - 1: xm = selPicX + selPicW \ 2
    y1 = selPicY: y2 = selPicY + selPicH - 1: ym = selPicY + selPicH \ 2
    d = 0
    If Abs(vx - x1) <= 4 Then d = 1
    If Abs(vx - x2) <= 4 Then d = 2
    If Abs(vx - xm) <= 4 And d = 0 Then d = 16
    e = 0
    If Abs(vy - y1) <= 4 Then e = 4
    If Abs(vy - y2) <= 4 Then e = 8
    If Abs(vy - ym) <= 4 And e = 0 Then e = 32
    If d = 0 Or e = 0 Then Exit Function
    If d = 16 And e = 32 Then Exit Function
    PicHandleAt = (d And 3) Or (e And 12)
End Function

Function DirCursor (d)
    Select Case d
        Case 1, 2: DirCursor = 2
        Case 4, 8: DirCursor = 3
        Case 5, 10: DirCursor = 4
        Case 6, 9: DirCursor = 5
        Case Else: DirCursor = 0
    End Select
End Function

' Picture character under a document point (dx relative to the ruler zero)
Function PicAt (dx, dy)
    PicAt = -1
    If nL = 0 Then Exit Function
    L = LineAtY(dy)
    If dy < Ln(L).y Or dy >= Ln(L).y + Ln(L).h Then Exit Function
    SetParaTabs Ln(L).tb
    xx = Ln(L).x0
    For k = Ln(L).s To Ln(L).e - 1
        w = WidthAt(k, xx)
        If Doc(k).c = 1 Then
            ph = Doc(k).ri \ 15
            bl = Ln(L).y + Ln(L).ac
            If dx >= xx And dx < xx + w And dy >= bl - ph And dy < bl Then PicAt = k: Exit Function
        End If
        xx = xx + w
    Next
End Function

Sub PicDragMove
    k = picDragK
    If k < 0 Or k > nC - 1 Then picDrag = 0: Exit Sub
    If Doc(k).c <> 1 Then picDrag = 0: Exit Sub
    ddx = mx - picMX: ddy = my - picMY
    If (picDir And 1) <> 0 Then ddx = -ddx
    If (picDir And 4) <> 0 Then ddy = -ddy
    nw = picSW: nh = picSH
    If (picDir And 3) <> 0 Then nw = picSW + ddx
    If (picDir And 12) <> 0 Then nh = picSH + ddy
    If (picDir And 3) <> 0 And (picDir And 12) <> 0 Then
        sx# = nw / picSW: sy# = nh / picSH
        If sy# > sx# Then sx# = sy#
        nw = Int(picSW * sx# + 0.5): nh = Int(picSH * sx# + 0.5)
    End If
    If nw < 8 Then nw = 8
    If nh < 8 Then nh = 8
    If nw > 2000 Then nw = 2000
    If nh > 2000 Then nh = 2000
    Doc(k).li = nw * 15: Doc(k).ri = nh * 15
    modified = -1: needLayout = -1: needRender = -1
    statusMsg$ = "Picture size: " + FmtUnits$(nw * 15) + " x " + FmtUnits$(nh * 15)
End Sub

Sub DlgPicture
    k = SelPic
    If k < 0 Then Exit Sub
    id = Doc(k).tb
    If id < 1 Or id > nPic Then Exit Sub
    asp# = picPH(id) / picPW(id)
    DlgBegin "Picture", 336, 192
    z = AddCtl(7, 8, 4, 214, 116, "Size", 0)
    z = AddCtl(1, 18, 28, 76, 16, "&Width:", 0)
    eW = AddCtl(3, 104, 24, 106, 21, FmtUnits$(Doc(k).li), 0)
    z = AddCtl(1, 18, 56, 76, 16, "&Height:", 0)
    eH = AddCtl(3, 104, 52, 106, 21, FmtUnits$(Doc(k).ri), 0)
    cK = AddCtl(4, 18, 88, 196, 18, "&Keep proportions", 0)
    dv(cK) = 1
    z = AddCtl(1, 8, 132, 320, 16, "Original size: " + NumS$(picPW(id)) + " x " + NumS$(picPH(id)) + " pixels", 0)
    bOK = AddCtl(2, 236, 10, 88, 23, "OK", 1)
    ddef(bOK) = -1
    bCn = AddCtl(2, 236, 38, 88, 23, "Cancel", 2)
    bOr = AddCtl(2, 236, 80, 88, 23, "&Original Size", 10)
    dlgFocus = eW
    Do
        r = DlgRun
        If r = 1000 + eW And dv(cK) <> 0 Then
            tw = ParseUnits(dt$(eW))
            If tw > 0 Then dt$(eH) = FmtUnits$(tw * asp#): dcar(eH) = Len(dt$(eH))
        End If
        If r = 1000 + eH And dv(cK) <> 0 Then
            tw = ParseUnits(dt$(eH))
            If tw > 0 Then dt$(eW) = FmtUnits$(tw / asp#): dcar(eW) = Len(dt$(eW))
        End If
        If r = 10 Then
            dt$(eW) = FmtUnits$(picPW(id) * 15): dt$(eH) = FmtUnits$(picPH(id) * 15)
            dcar(eW) = Len(dt$(eW)): dcar(eH) = Len(dt$(eH))
        End If
    Loop Until r = 1 Or r = 2
    DlgEnd
    If r <> 1 Then Exit Sub
    nw = ParseUnits(dt$(eW)): nh = ParseUnits(dt$(eH))
    If nw < 60 Then nw = 60
    If nh < 60 Then nh = 60
    If nw > 30000 Then nw = 30000
    If nh > 30000 Then nh = 30000
    BeginEdit 0
    Doc(k).li = nw: Doc(k).ri = nh
    AfterEdit
End Sub

'--- picture data helpers -------------------------------------------
Function TempPicFile$ (ext$)
    t$ = Environ$("TEMP")
    If t$ = "" Then t$ = _StartDir$
    TempPicFile$ = t$ + pathSep$ + "inkpad_pic" + ext$
End Function

Function HexDecode$ (h$)
    n = Len(h$) \ 2
    o$ = Space$(n)
    For i = 1 To n
        Asc(o$, i) = hexVal(Asc(h$, i * 2 - 1)) * 16 + hexVal(Asc(h$, i * 2))
    Next
    HexDecode$ = o$
End Function

Function HexLines$ (d$)
    n = Len(d$)
    nl0 = n \ 64 + 1
    o$ = Space$(n * 2 + nl0 * 2)
    p = 1
    For i = 1 To n
        Mid$(o$, p, 2) = hexTab$(Asc(d$, i))
        p = p + 2
        If i Mod 64 = 0 Then
            Mid$(o$, p, 2) = Chr$(13) + Chr$(10)
            p = p + 2
        End If
    Next
    HexLines$ = Left$(o$, p - 1)
End Function

' 24-bit bitmap (DIB, no file header) of an image, for saving in RTF
Function MakeDib$ (img)
    Dim c As _Unsigned Long
    w = _Width(img): h = _Height(img)
    rowB = ((w * 3 + 3) \ 4) * 4
    hdr$ = MKL$(40) + MKL$(w) + MKL$(h) + MKI$(1) + MKI$(24) + MKL$(0) + MKL$(rowB * h) + MKL$(2835) + MKL$(2835) + MKL$(0) + MKL$(0)
    pix$ = String$(rowB * h, 0)
    _Source img
    For y = 0 To h - 1
        q = (h - 1 - y) * rowB + 1
        For x = 0 To w - 1
            c = Point(x, y)
            a = _Alpha32(c): r = _Red32(c): g = _Green32(c): b = _Blue32(c)
            If a < 255 Then
                r = (r * a + 255 * (255 - a)) \ 255
                g = (g * a + 255 * (255 - a)) \ 255
                b = (b * a + 255 * (255 - a)) \ 255
            End If
            Asc(pix$, q) = b: Asc(pix$, q + 1) = g: Asc(pix$, q + 2) = r
            q = q + 3
        Next
    Next
    _Source scrImg
    MakeDib$ = hdr$ + pix$
End Function

' Turns stored picture data back into an image (fmt 1 PNG, 2 JPEG, 3 DIB)
Function ImageFromData (d$, fmt)
    ImageFromData = -1
    If Len(d$) < 16 Then Exit Function
    If fmt = 3 Then
        hs = CVL(Mid$(d$, 1, 4))
        bc = CVI(Mid$(d$, 15, 2))
        comp = CVL(Mid$(d$, 17, 4))
        pal = 0
        If hs >= 40 Then pal = CVL(Mid$(d$, 33, 4))
        If pal = 0 And bc <= 8 And bc > 0 Then pal = 2 ^ bc
        extra = 0
        If comp = 3 And hs = 40 Then extra = 12
        offs = 14 + hs + pal * 4 + extra
        f$ = "BM" + MKL$(14 + Len(d$)) + MKL$(0) + MKL$(offs) + d$
        t$ = TempPicFile$(".bmp")
    ElseIf fmt = 2 Then
        f$ = d$: t$ = TempPicFile$(".jpg")
    Else
        f$ = d$: t$ = TempPicFile$(".png")
    End If
    ff = FreeFile
    Open t$ For Output As #ff
    Close #ff
    ff = FreeFile
    Open t$ For Binary As #ff
    Put #ff, 1, f$
    Close #ff
    ImageFromData = _LoadImage(t$, 32)
    Kill t$
End Function

' Finds the bitmap inside a Windows metafile (how modern WordPad saves pictures)
Function ExtractWmfDib$ (d$)
    ExtractWmfDib$ = ""
    n = Len(d$)
    If n < 18 Then Exit Function
    p = CVI(Mid$(d$, 3, 2)) * 2 + 1
    If p < 19 Then p = 19
    Do While p + 6 <= n
        rsz = CVL(Mid$(d$, p, 4)) * 2
        fnc = CVI(Mid$(d$, p + 4, 2)) And &HFFFF&
        If rsz < 6 Or fnc = 0 Then Exit Do
        dibAt = 0
        Select Case fnc
            Case &HF43: dibAt = p + 6 + 22
            Case &HB41: dibAt = p + 6 + 20
            Case &H940: dibAt = p + 6 + 16
            Case &HD33: dibAt = p + 6 + 18
        End Select
        If dibAt > 0 And dibAt < p + rsz Then
            ExtractWmfDib$ = Mid$(d$, dibAt, p + rsz - dibAt)
            Exit Function
        End If
        p = p + rsz
    Loop
End Function

' Called when a {\pict ...} group closes while reading RTF
Sub RtfFinishPict
    If rpRaw$ <> "" Then d$ = rpRaw$ Else d$ = HexDecode$(rpHex$)
    rpHex$ = "": rpRaw$ = ""
    fmt = rpPicType
    If fmt = 4 Then
        d$ = ExtractWmfDib$(d$)
        fmt = 3
    End If
    If fmt < 1 Or fmt > 3 Or d$ = "" Then Exit Sub
    img = ImageFromData(d$, fmt)
    If img >= -1 Then Exit Sub
    id = AddPic(img, d$, fmt)
    If id = 0 Then Exit Sub
    If rpPicGW > 0 Then wtw = rpPicGW Else wtw = picPW(id) * 15
    If rpPicGH > 0 Then htw = rpPicGH Else htw = picPH(id) * 15
    wtw = wtw * rpPicSX \ 100: htw = htw * rpPicSY \ 100
    If wtw < 15 Then wtw = 15
    If htw < 15 Then htw = 15
    If wtw > 31000 Then wtw = 31000
    If htw > 31000 Then htw = 31000
    appendTb = id
    AppendRec 1, RtfFace(rpF), rpFs, rpSt, rpCo, 0, wtw, htw, 0, 0
    appendTb = 0
End Sub

' RTF text for picture character k
Function PictRtf$ (k)
    PictRtf$ = ""
    id = Doc(k).tb
    If id < 1 Or id > nPic Then Exit Function
    If picFmt(id) = 0 Then
        If picImg(id) >= -1 Then Exit Function
        picData$(id) = MakeDib$(picImg(id))
        picFmt(id) = 3
    End If
    Select Case picFmt(id)
        Case 1: t$ = "\pngblip"
        Case 2: t$ = "\jpegblip"
        Case Else: t$ = "\dibitmap0"
    End Select
    h$ = "{\pict" + t$ + "\picw" + NumS$(picPW(id)) + "\pich" + NumS$(picPH(id))
    h$ = h$ + "\picwgoal" + NumS$(Doc(k).li) + "\pichgoal" + NumS$(Doc(k).ri) + Chr$(13) + Chr$(10)
    PictRtf$ = h$ + HexLines$(picData$(id)) + "}"
End Function

'=====================================================================
'  READING A PICTURE FROM THE CLIPBOARD
'  Asks Windows directly for the PNG copy (screenshots, browsers) or the
'  standard bitmap (CF_DIB), then falls back on QB64's _CLIPBOARDIMAGE.
'=====================================================================
Function ClipBytes$ (fmt)
    Dim hData As _Offset, ptr As _Offset, mb As _MEM
    ClipBytes$ = ""
    hData = GetClipboardData(fmt)
    If hData = 0 Then Exit Function
    ptr = GlobalLock(hData)
    If ptr = 0 Then Exit Function
    sz = GlobalSize(hData)
    If sz > 0 And sz < 200000000 Then
        d$ = Space$(sz)
        mb = _Mem(ptr, sz)
        _MemGet mb, mb.OFFSET, d$
        ClipBytes$ = d$
    End If
    r = GlobalUnlock(hData)
End Function

Function ReadClipPicture
    ReadClipPicture = -1
    clipImgData$ = "": clipImgFmt = 0: clipDiag$ = ""
    If isWin Then
        pngFmt = RegisterClipboardFormatA("PNG" + Chr$(0))
        hasPng = 0: hasDib = 0: hasBmp = 0
        If pngFmt <> 0 Then
            If IsClipboardFormatAvailable(pngFmt) <> 0 Then hasPng = -1
        End If
        If IsClipboardFormatAvailable(8) <> 0 Then hasDib = -1
        If IsClipboardFormatAvailable(2) <> 0 Then hasBmp = -1
        clipDiag$ = "Picture formats on the Clipboard:  PNG " + YesNo$(hasPng) + ",  bitmap (DIB) " + YesNo$(hasDib) + ",  bitmap handle " + YesNo$(hasBmp) + "."
        If hasPng <> 0 Or hasDib <> 0 Then
            ok = 0
            For tries = 1 To 5
                If OpenClipboard(hwnd) <> 0 Then ok = -1: Exit For
                _Delay 0.02
            Next
            If ok Then
                d$ = "": fmt = 0
                If hasPng Then
                    d$ = ClipBytes$(pngFmt): fmt = 1
                End If
                If d$ = "" And hasDib <> 0 Then
                    d$ = ClipBytes$(8): fmt = 3
                End If
                r = CloseClipboard
                If d$ <> "" Then
                    img = ImageFromData(d$, fmt)
                    If img < -1 Then
                        clipImgData$ = d$: clipImgFmt = fmt
                        ReadClipPicture = img
                        Exit Function
                    End If
                    clipDiag$ = clipDiag$ + Chr$(10) + "The picture data was found but could not be decoded."
                Else
                    clipDiag$ = clipDiag$ + Chr$(10) + "The picture data could not be read."
                End If
            Else
                clipDiag$ = clipDiag$ + Chr$(10) + "The Clipboard was busy."
            End If
        End If
    End If
    ' last resort: QB64's own reader
    img = _ClipboardImage
    If img < -1 Then ReadClipPicture = img
End Function

Function YesNo$ (v)
    If v Then YesNo$ = "yes" Else YesNo$ = "no"
End Function

' Clipboard text, but only if Windows says the Clipboard really holds text
' (QB64's _CLIPBOARD$ can return old text after a picture has been copied)
Function ClipText$
    ClipText$ = ""
    If isWin Then
        If IsClipboardFormatAvailable(1) = 0 And IsClipboardFormatAvailable(13) = 0 And IsClipboardFormatAvailable(7) = 0 Then Exit Function
    End If
    ClipText$ = _Clipboard$
End Function

