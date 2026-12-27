; *******************************************************************************
;
;                           PBB_RedundancyTool.pb
;
;         Semi-Intelligent Lexical Code Redundancy Detector (Engine + Test UI)
;
; *******************************************************************************
;
; ===============================================================================
; 1. ENGINE STRUCTURES (ZERO UI DEPENDENCIES — READY FOR FUTURE ENGINE SPLIT)
; ===============================================================================
;
; WordFlags bit layout per interned WordID (unsigned byte):
;   bits 0..2 = control-flow family (1=If, 2=Select, 3=For, 4=While, 5=Repeat, 6=With)
;   bits 3..6 = Open ($08), Close ($10), Mid ($20), Exit ($40: 1=LoopExit, 2=ProcRet)
;   bit  7    = UI gadget call ($80)
#RD_WF_Open       = $08
#RD_WF_Close      = $10
#RD_WF_Mid        = $20
#RD_WF_LoopExit   = $41
#RD_WF_ProcRet    = $42
#RD_WF_CtrlMask   = $78
#RD_WF_UI         = $80
#RD_Sem_Off       = 0 ; Lexical redundancy only
#RD_Sem_Full      = 1 ; Lexical + semantic boost + pure semantic matches
#RD_Sem_BoostOnly = 2 ; Lexical + semantic confidence boost only (no pure Sem)
#RD_Sem_Only      = 3 ; Pure semantic overlap only (skip lexical unit scan)
;
Structure RD_Config
  MinWindow.i        ; Minimum seed window length in tokens (default: 20)
  MinScorePct.i      ; Minimum combined score percentage 0..100 (default: 70)
  NormalizeLit.i     ; #True: map strings to $str and numbers to $num
  SkipVarDecls.i        ; #True: skip Protected / Static / Shared / Define lines
  IgnoreCrossExternal.i ; #True: ignore pairs between two different external library files
  SkipStandaloneFiles.i ; #True: skip include files containing 'CompilerIf #PB_Compiler_IsMainFile'
  MaxPerBlockPair.i  ; Maximum kept pairs per (BlockA, BlockB) couple (default: 2, 0 = unlimited)
  MaxResults.i       ; Maximum number of deduplicated pairs returned (default: 200)
  FilterByGain.i     ; #True: keep only extractable matches with EstGain > 0 and sort by EstGain
  IncludeSemantic.i  ; #RD_Sem_Off / #RD_Sem_Full / #RD_Sem_BoostOnly / #RD_Sem_Only
EndStructure
;
Structure RD_Block
  FileName.s
  DisplayName.s
  StartTok.i
  TokCount.i
  IsExternal.i
  ElemFixedID.i
  StartPos.i
  EndPos.i
  LineCount.i
EndStructure
;
Structure RD_Unit
  BlockIdx.i
  StartTok.i
  TokLen.i
EndStructure
;
Structure RD_PostEntry
  SeedIdx.i
  NextIdx.i
EndStructure
;
Structure RD_Match
  BlockA.i
  BlockB.i
  StartTokA.i
  StartTokB.i
  TokLen.i
  TokLenA.i
  TokLenB.i
  LineA1.i
  LineA2.i
  LineB1.i
  LineB2.i
  StartPosA.i
  EndPosA.i
  StartPosB.i
  EndPosB.i
  Score.f
  RankMetric.f
  ClusterID.i
  ClusterSize.i
  Extractable.i
  EstGain.i
  DiffVars.i      ; Estimated number of diverging identifiers/literals requiring parameterization
  IsUI.b          ; #True when Zone A contains >= 3 UI gadget calls (flags repetitive UI layout)
  SemTag.s        ; Optional semantic tag: "Sem" or "Lex+Sem"
  ClusterSites.s  ; Comma-separated list of extra cluster sites when ClusterSize > 2
EndStructure
;
Structure RD_Index
  TokCount.i
  WordCount.i
  BlockCount.i
  UnitCount.i
  Array TokWord.i(0)
  Array TokPos.i(0)
  Array TokFlags.b(0)
  Array WordFreq.i(0)
  Array WordFlags.a(0) ; Bitmask per WordID (#RD_WF_*: control-flow role/family and UI gadget tag)
  Array LcsPrev.i(0)
  Array Blocks.RD_Block(0)
  Array Units.RD_Unit(0)
  Map WordMap.i()
EndStructure
;
; ===============================================================================
; 2. PURE ENGINE: TOKENIZATION, WEIGHTED SCORING & SEED-AND-EXTEND SEARCH
; ===============================================================================
;
Procedure RD_PushToken(*Idx.RD_Index, Tok$, CharPos, Flags.b = 0)
  ;
  ; Role: Interns lowercase 'Tok$' into *Idx\WordMap() as a 1-based WordID, tags its control-flow/UI
  ;       bitmask once in *Idx\WordFlags(), and appends (WordID, CharPos, Flags) to the flat token arrays.
  ;
  Protected WordID, Cap, wf
  ;
  If FindMapElement(*Idx\WordMap(), Tok$)
    WordID = *Idx\WordMap()
  Else
    *Idx\WordCount + 1
    WordID = *Idx\WordCount
    *Idx\WordMap(Tok$) = WordID
    If WordID > ArraySize(*Idx\WordFreq())
      ReDim *Idx\WordFreq(WordID * 2 + 256)
      ReDim *Idx\WordFlags(WordID * 2 + 256)
    EndIf
    Select Tok$
      Case "if"                : wf = #RD_WF_Open  | 1
      Case "else", "elseif"    : wf = #RD_WF_Mid   | 1
      Case "endif"             : wf = #RD_WF_Close | 1
      Case "select"            : wf = #RD_WF_Open  | 2
      Case "case", "default"   : wf = #RD_WF_Mid   | 2
      Case "endselect"         : wf = #RD_WF_Close | 2
      Case "for", "foreach"    : wf = #RD_WF_Open  | 3
      Case "next"              : wf = #RD_WF_Close | 3
      Case "while"             : wf = #RD_WF_Open  | 4
      Case "wend"              : wf = #RD_WF_Close | 4
      Case "repeat"            : wf = #RD_WF_Open  | 5
      Case "until", "forever"  : wf = #RD_WF_Close | 5
      Case "with"              : wf = #RD_WF_Open  | 6
      Case "endwith"           : wf = #RD_WF_Close | 6
      Case "break", "continue" : wf = #RD_WF_LoopExit
      Case "procedurereturn"   : wf = #RD_WF_ProcRet
      Default
        If FindString(Tok$, "gadget") : wf = #RD_WF_UI : EndIf
    EndSelect
    *Idx\WordFlags(WordID) = wf
  EndIf
  *Idx\WordFreq(WordID) + 1
  ;
  Cap = ArraySize(*Idx\TokWord())
  If *Idx\TokCount >= Cap
    ReDim *Idx\TokWord(Cap * 2 + 4096)
    ReDim *Idx\TokPos(Cap * 2 + 4096)
    ReDim *Idx\TokFlags(Cap * 2 + 4096)
  EndIf
  *Idx\TokWord(*Idx\TokCount)  = WordID
  *Idx\TokPos(*Idx\TokCount)   = CharPos
  *Idx\TokFlags(*Idx\TokCount) = Flags
  *Idx\TokCount + 1
EndProcedure
;
Procedure RD_TokenizeBlock(*Idx.RD_Index, *Buf.String, StartPos, EndPos, *Cfg.RD_Config, Map LocalVars.i(), HasDeadZones.b = #True)
  ;
  ; Role: Single-pass pointer tokenizer over [StartPos, EndPos] reusing PBBrowser's native lexer
  ;       primitives, skipping inactive DeadZones(), comments, and optional local var declarations.
  ;
  Protected *StringStartingAdr, *Char.Character, *Limit.Character
  Protected CurPos, NextPos, c, c2, IsStmtStart, IsLineStart, ParaBreak, FirstCh, PrevBackslash, HasModPrefix
  Protected Tok$, Op$
  ;
  If *Buf = 0 Or StartPos < 1 Or EndPos < StartPos : ProcedureReturn : EndIf
  *StringStartingAdr = @*Buf\s
  *Char              = PosToChar(*StringStartingAdr, StartPos)
  *Limit             = PosToChar(*StringStartingAdr, EndPos) + SizeOf(Character)
  IsStmtStart        = #True
  ;
  While *Char < *Limit And *Char\c <> 0
    CurPos = CharToPos(*Char)
    If HasDeadZones
      NextPos = SkipDeadZoneInCurrentFile(CurPos)
      If NextPos > CurPos
        *Char = PosToChar(*StringStartingAdr, NextPos)
        If *Char >= *Limit : Break : EndIf
        IsStmtStart = #True
        Continue
      EndIf
    EndIf
    ;
    c = *Char\c
    If c = #Space Or c = #NonBreakableSpace
      SkipSpaces(*Char)
      Continue
    ElseIf c = #CR
      If IsLineStart : ParaBreak = #True : EndIf
      GoNextChar(*Char)
      IsStmtStart = #True
      IsLineStart = #True
      Continue
    ElseIf c = ';'
      If IsStmtStart : ParaBreak = #True : EndIf
      IsLineStart = #False
      GoToEOL_AndExtractComment(@*Char)
      Continue
    ElseIf c = ':'
      IsLineStart = #False
      If IsModuleUsage(@*Char)
        IsStmtStart = #False
      Else
        GoNextChar(*Char)
        IsStmtStart = #True
      EndIf
      Continue
    ElseIf IsStringOrCharLiteralStart(*Char)
      IsLineStart = #False
      ExtractOrSkipNextString(@*Char, c, #True)
      If *Cfg\NormalizeLit
        RD_PushToken(*Idx, "$str", CurPos, Bool(IsStmtStart) | (Bool(ParaBreak) << 1))
        ParaBreak = #False
      EndIf
      IsStmtStart = #False
      Continue
    EndIf
    ;
    If IsPBSeparator(c)
      Op$ = ""
      c2  = PeekC(*Char + SizeOf(Character))
      Select c
        Case '=' : Op$ = "="
        Case '<' : If c2 = '>' Or c2 = '=' : Op$ = "<" + Chr(c2) : GoNextChar(*Char) : Else : Op$ = "<" : EndIf
        Case '>' : If c2 = '=' : Op$ = ">=" : GoNextChar(*Char) : Else : Op$ = ">" : EndIf
        Case '+', '-', '*', '/', '&', '|', '!' : Op$ = Chr(c)
      EndSelect
      GoNextChar(*Char)
      IsLineStart   = #False
      PrevBackslash = Bool(c = '\')
      If Op$ <> ""
        RD_PushToken(*Idx, Op$, CurPos, Bool(IsStmtStart) | (Bool(ParaBreak) << 1))
        IsStmtStart = #False : ParaBreak = #False
      EndIf
      Continue
    EndIf
    ;
    IsLineStart = #False
    Tok$ = LCase(ExtractOrSkipNextToken(*StringStartingAdr, @*Char))
    If Tok$ = ""
      GoNextChar(*Char)
      PrevBackslash = #False
      Continue
    EndIf
    HasModPrefix = IsModuleUsage(@*Char)
    If HasModPrefix
      Tok$ + "::" + LCase(ExtractOrSkipNextToken(*StringStartingAdr, @*Char))
    EndIf
    ;
    If IsStmtStart And *Cfg\SkipVarDecls
      If Tok$ = "protected" Or Tok$ = "static" Or Tok$ = "shared" Or Tok$ = "define"
        SkipToEndOfStatement(@*Char, *Limit, #True)
        IsStmtStart = #True : PrevBackslash = #False
        Continue
      EndIf
    EndIf
    ;
    FirstCh = Asc(Tok$)
    If *Cfg\NormalizeLit
      If (FirstCh >= '0' And FirstCh <= '9') Or FirstCh = '$' Or FirstCh = '%'
        Tok$ = "$num"
      ElseIf PrevBackslash = #False And HasModPrefix = #False And FindMapElement(LocalVars(), Tok$)
        Tok$ = "$var"
      EndIf
    EndIf
    RD_PushToken(*Idx, Tok$, CurPos, Bool(IsStmtStart) | (Bool(ParaBreak) << 1))
    IsStmtStart = #False : ParaBreak = #False : PrevBackslash = #False
  Wend
EndProcedure
;
Procedure RD_BuildLocalVarsMap(Map ProcLocalVars.s())
  ;
  ; Role: Single pass over ElementList() indexing declared local variables per enclosing Procedure/Macro FixedID.
  ;
  Protected VarName$, ContCnt, ContIdx, ContID
  ;
  ForEach ElementList()
    If ElementList()\Type <> #PBBVariable : Continue : EndIf
    If ElementList()\VariableSpecie = "Global" Or ElementList()\VariableSpecie = "Threaded" Or ElementList()\VariableSpecie = "Shared" : Continue : EndIf
    VarName$ = LTrim(ElementList()\PurifiedName, "*")
    If VarName$ = "" : Continue : EndIf
    If ElementList()\LocalVarContainer > 0 : ProcLocalVars(Str(ElementList()\LocalVarContainer)) + VarName$ + #TAB$ : EndIf
    If ElementList()\Continued <> ""
      ContCnt = CountString(ElementList()\Continued, #CR$) + 1
      For ContIdx = 1 To ContCnt
        ContID = Val(StringField(StringField(ElementList()\Continued, ContIdx, #CR$), 5, #TAB$))
        If ContID > 0 : ProcLocalVars(Str(ContID)) + VarName$ + #TAB$ : EndIf
      Next
    EndIf
  Next
EndProcedure
;
Procedure RD_TokenizeProject(*Idx.RD_Index, *Cfg.RD_Config)
  ;
  ; Role: Builds the flat token corpus from all active Procedures and Macros in ElementList().
  ;
  Protected *SavedElem, *SavedFile, *Buf.String
  Protected FileName$, LastFile$, ModName$, DeclName$, MainFileLow$, VarName$, AllLocals$
  Protected StartPos, EndPos, HeaderEnd, IDELimit, BlockStart, IsExt, LocCnt, LocIdx
  Protected HasDeadZones.b
  Protected NewMap StandaloneCache.i()
  Protected NewMap ProcLocalVars.s()
  Protected NewMap LocalVars.i()
  ;
  MainFileLow$ = LCase(PBBFicPrincipalPB$)
  ClearStructure(*Idx, RD_Index) : InitializeStructure(*Idx, RD_Index)
  ReDim *Idx\TokWord(8191) : ReDim *Idx\TokPos(8191) : ReDim *Idx\TokFlags(8191)
  ReDim *Idx\WordFreq(1023) : ReDim *Idx\WordFlags(1023) : ReDim *Idx\Blocks(255)
  ;
  *SavedElem = @ElementList()
  *SavedFile = @PBB_FileListing()
  If *Cfg\NormalizeLit : RD_BuildLocalVarsMap(ProcLocalVars()) : EndIf
  ;
  ForEach ElementList()
    If SendPipeKeepAlive() = #False : Break : EndIf
    If ElementList()\Type <> #PBBProcedure And ElementList()\Type <> #PBBMacro
      Continue
    EndIf
    FileName$ = ElementList()\FileName
    If FileName$ = "" Or IsFileInMemory(FileName$) = #False Or PBB_FileListing()\ExcludedByCompilerIf
      Continue
    EndIf
    *Buf = GetPointedCodeFromFile(FileName$, #False)
    If *Buf = 0 Or *Buf\s = "" : Continue : EndIf
    ;
    If *Cfg\SkipStandaloneFiles And LCase(FileName$) <> MainFileLow$
      If FindMapElement(StandaloneCache(), FileName$) = 0
        StandaloneCache(FileName$) = PBBTH_IsStandaloneFile(*Buf)
      EndIf
      If StandaloneCache(FileName$) : Continue : EndIf
    EndIf
    ;
    If FileName$ <> LastFile$
      LastFile$    = FileName$
      IDELimit     = FindIDENotations(*Buf) - 1
      IsExt        = Bool(Left(FullAddressToRelativeAddress(FileName$, PBBFicPrincipalPB$), 3) = "..\")
      HasDeadZones = Bool(ListSize(PBB_FileListing()\DeadZones()) > 0)
    EndIf
    StartPos  = ElementList()\StartingPos
    EndPos    = ElementList()\EndingPos
    If EndPos > IDELimit : EndPos = IDELimit : EndIf
    HeaderEnd = GetProcedureHeaderEndPos(*Buf, StartPos, EndPos)
    If HeaderEnd > StartPos And HeaderEnd < EndPos
      StartPos = HeaderEnd + 1
    EndIf
    If EndPos <= StartPos : Continue : EndIf
    ;
    BlockStart = *Idx\TokCount
    If *Cfg\NormalizeLit
      ClearMap(LocalVars())
      AllLocals$ = Trim(ElementList()\Parameters, #TAB$)
      If FindMapElement(ProcLocalVars(), Str(ElementList()\FixedID))
        If AllLocals$ <> "" : AllLocals$ + #TAB$ : EndIf
        AllLocals$ + ProcLocalVars()
      EndIf
      If AllLocals$ <> ""
        LocCnt = CountString(AllLocals$, #TAB$) + 1
        For LocIdx = 1 To LocCnt
          VarName$ = LTrim(PurifyElementName(StringField(AllLocals$, LocIdx, #TAB$)), "*")
          If VarName$ <> "" : LocalVars(VarName$) = 1 : EndIf
        Next
      EndIf
    EndIf
    RD_TokenizeBlock(*Idx, *Buf, StartPos, EndPos, *Cfg, LocalVars(), HasDeadZones)
    If *Idx\TokCount - BlockStart >= *Cfg\MinWindow Or *Cfg\IncludeSemantic
      If *Idx\BlockCount > ArraySize(*Idx\Blocks())
        ReDim *Idx\Blocks(*Idx\BlockCount * 2 + 128)
      EndIf
      DeclName$ = Trim(StringField(ElementList()\Declaration, 1, "("))
      ModName$  = GetEnclosingModuleName(ElementList()\EnclosingModuleID)
      If ModName$ <> "" : DeclName$ = ModName$ + "::" + DeclName$ : EndIf
      *Idx\Blocks(*Idx\BlockCount)\FileName    = FileName$                  : *Idx\Blocks(*Idx\BlockCount)\DisplayName = DeclName$
      *Idx\Blocks(*Idx\BlockCount)\StartTok    = BlockStart                 : *Idx\Blocks(*Idx\BlockCount)\TokCount    = *Idx\TokCount - BlockStart
      *Idx\Blocks(*Idx\BlockCount)\IsExternal  = IsExt                      : *Idx\Blocks(*Idx\BlockCount)\ElemFixedID = ElementList()\FixedID
      *Idx\Blocks(*Idx\BlockCount)\StartPos    = ElementList()\StartingPos  : *Idx\Blocks(*Idx\BlockCount)\EndPos      = EndPos
      *Idx\Blocks(*Idx\BlockCount)\LineCount   = PBBTH_CountSpanLines(*Buf, ElementList()\StartingPos, EndPos)
      *Idx\BlockCount + 1
    EndIf
  Next
  ;
  If *SavedElem : ChangeCurrentElement(ElementList(), *SavedElem)     : Else : ResetList(ElementList())     : EndIf
  If *SavedFile : ChangeCurrentElement(PBB_FileListing(), *SavedFile) : Else : ResetList(PBB_FileListing()) : EndIf
  ReDim *Idx\Units(255) : ReDim *Idx\LcsPrev(512)
EndProcedure
;
Procedure.i RD_BandedLCS(*Idx.RD_Index, StartA, LenA, StartB, LenB, MinScore.f)
  ;
  ; Role: Computes the Longest Common Subsequence length between two token spans using
  ;       prefix/suffix trimming, single-row narrow-band DP, and early exit when MinScore is unreachable.
  ;
  Protected OrigSum, ReqLcs, Common, Band, InitMax, i, j, jMin, jMax, wA, Diag, Up, LeftV
  ;
  If LenA <= 0 Or LenB <= 0 : ProcedureReturn 0 : EndIf
  OrigSum = LenA + LenB : ReqLcs = Int(MinScore * OrigSum * 0.5 - 0.001)
  While LenA > 0 And LenB > 0 And *Idx\TokWord(StartA) = *Idx\TokWord(StartB)
    Common + 1 : StartA + 1 : StartB + 1 : LenA - 1 : LenB - 1
  Wend
  While LenA > 0 And LenB > 0 And *Idx\TokWord(StartA + LenA - 1) = *Idx\TokWord(StartB + LenB - 1)
    Common + 1 : LenA - 1 : LenB - 1
  Wend
  If LenA = 0 Or LenB = 0 : ProcedureReturn Common : EndIf
  ;
  Band = Int((1.0 - MinScore) * OrigSum * 0.5) + 12
  If Band < 16 : Band = 16 : EndIf
  If Abs(LenA - LenB) > Band : ProcedureReturn 0 : EndIf
  If LenB + 1 > ArraySize(*Idx\LcsPrev()) : ReDim *Idx\LcsPrev(LenB + 128) : EndIf
  ;
  InitMax = Band + 1 : If InitMax > LenB : InitMax = LenB : EndIf
  For j = 0 To InitMax : *Idx\LcsPrev(j) = 0 : Next
  For i = 1 To LenA
    wA   = *Idx\TokWord(StartA + i - 1)
    jMin = i - Band : If jMin < 1 : jMin = 1 : EndIf
    jMax = i + Band : If jMax > LenB : jMax = LenB : EndIf
    Diag = *Idx\LcsPrev(jMin - 1) : LeftV = 0
    For j = jMin To jMax
      Up = *Idx\LcsPrev(j)
      If wA = *Idx\TokWord(StartB + j - 1)
        LeftV = Diag + 1
      ElseIf Up > LeftV
        LeftV = Up
      EndIf
      Diag = Up : *Idx\LcsPrev(j) = LeftV
    Next
    If Common + LeftV + (LenA - i) < ReqLcs : ProcedureReturn 0 : EndIf
    If jMax < LenB : *Idx\LcsPrev(jMax + 1) = 0 : EndIf
  Next
  ProcedureReturn Common + *Idx\LcsPrev(LenB)
EndProcedure
;
Procedure.i RD_SpanOverlap(S1, L1, S2, L2)
  ;
  ; Role: Returns the token overlap count between spans [S1, S1+L1) and [S2, S2+L2) (<= 0 if disjoint).
  ;
  Protected MaxS = S1, MinE = S1 + L1, End2 = S2 + L2
  ;
  If S2 > MaxS : MaxS = S2 : EndIf
  If End2 < MinE : MinE = End2 : EndIf
  ProcedureReturn MinE - MaxS
EndProcedure
;
Procedure RD_PushUnit(*Idx.RD_Index, BlockIdx, StartTok, TokLen)
  ;
  ; Role: Appends a syntactically balanced code unit to *Idx\Units().
  ;
  If *Idx\UnitCount > ArraySize(*Idx\Units())
    ReDim *Idx\Units(*Idx\UnitCount * 2 + 256)
  EndIf
  *Idx\Units(*Idx\UnitCount)\BlockIdx = BlockIdx
  *Idx\Units(*Idx\UnitCount)\StartTok = StartTok
  *Idx\Units(*Idx\UnitCount)\TokLen   = TokLen
  *Idx\UnitCount + 1
EndProcedure
;
Procedure RD_PushFlatRunUnits(*Idx.RD_Index, BlockIdx, RunStart, RunLen, MinWin, MaxBlockLen)
  ;
  ; Role: Emits a flat control-flow-free paragraph as a unit, and subdivides long separator-free
  ;       runs (>= 2*MinWin tokens) into statement-aligned slices of 4 and 8 statements.
  ;
  Protected i, StmtCnt, sIdx, Span, EndTok, SliceLen
  Protected Dim StmtStarts.i(31)
  ;
  If RunLen < MinWin Or RunLen >= MaxBlockLen : ProcedureReturn : EndIf
  RD_PushUnit(*Idx, BlockIdx, RunStart, RunLen)
  If RunLen < MinWin * 2 : ProcedureReturn : EndIf
  ;
  ; Collect statement start offsets inside the long flat run
  For i = 0 To RunLen - 1
    If *Idx\TokFlags(RunStart + i) & 1
      If StmtCnt > ArraySize(StmtStarts()) : ReDim StmtStarts(StmtCnt * 2 + 32) : EndIf
      StmtStarts(StmtCnt) = RunStart + i
      StmtCnt + 1
    EndIf
  Next
  If StmtCnt < 5 : ProcedureReturn : EndIf
  ;
  For Span = 4 To 8 Step 4
    If Span >= StmtCnt : Break : EndIf
    For sIdx = 0 To StmtCnt - Span Step 2
      If sIdx + Span < StmtCnt
        EndTok = StmtStarts(sIdx + Span)
      Else
        EndTok = RunStart + RunLen
      EndIf
      SliceLen = EndTok - StmtStarts(sIdx)
      If SliceLen >= MinWin And SliceLen < RunLen
        RD_PushUnit(*Idx, BlockIdx, StmtStarts(sIdx), SliceLen)
      EndIf
    Next
  Next
EndProcedure
;
Procedure.i RD_BuildUnitIndex(*Idx.RD_Index, MinWin, MaxPostFreq, Array WordPostHead.i(1), Array Postings.RD_PostEntry(1), Array UnitRareW.i(1))
  ;
  ; Role: Extracts all balanced syntactic units (whole Procedures/Macros and internal control-flow
  ;       blocks >= MinWin tokens) and indexes the 6 rarest tokens per unit. Returns UnitCount.
  ;
  Protected b, i, k, w, wf, Freq, StartB, LenB, Depth, ULen, RunStart, CurTok, uA, PostCount, RareCnt, MaxSlot, MaxSlotFreq
  Protected Dim StackStart.i(64)
  Protected Dim RareTmpW.i(5)
  Protected Dim RareTmpF.i(5)
  ;
  *Idx\UnitCount = 0
  For i = 0 To *Idx\WordCount : WordPostHead(i) = -1 : Next
  ;
  ; 1. Extract whole procedures/macros and balanced internal control-flow blocks
  For b = 0 To *Idx\BlockCount - 1
    StartB = *Idx\Blocks(b)\StartTok
    LenB   = *Idx\Blocks(b)\TokCount
    If LenB >= MinWin : RD_PushUnit(*Idx, b, StartB, LenB) : EndIf
    Depth    = 0
    RunStart = -1
    For i = 0 To LenB - 1
      CurTok = StartB + i
      wf     = *Idx\WordFlags(*Idx\TokWord(CurTok))
      If wf & #RD_WF_Open
        If Depth < 64 : StackStart(Depth) = CurTok : Depth + 1 : EndIf
      ElseIf wf & #RD_WF_Close
        If Depth > 0
          Depth - 1
          ULen = CurTok - StackStart(Depth) + 1
          If ULen >= MinWin And ULen < LenB : RD_PushUnit(*Idx, b, StackStart(Depth), ULen) : EndIf
        EndIf
      ElseIf (wf & #RD_WF_Mid) = 0
        If RunStart >= 0 And (*Idx\TokFlags(CurTok) & 2)
          RD_PushFlatRunUnits(*Idx, b, RunStart, CurTok - RunStart, MinWin, LenB)
          RunStart = CurTok
        ElseIf RunStart < 0 And (*Idx\TokFlags(CurTok) & 1)
          RunStart = CurTok
        EndIf
        Continue
      EndIf
      If RunStart >= 0 : RD_PushFlatRunUnits(*Idx, b, RunStart, CurTok - RunStart, MinWin, LenB) : RunStart = -1 : EndIf
    Next
    If RunStart >= 0
      RD_PushFlatRunUnits(*Idx, b, RunStart, (StartB + LenB) - RunStart, MinWin, LenB)
    EndIf
  Next
  If *Idx\UnitCount < 2 : ProcedureReturn *Idx\UnitCount : EndIf
  ;
  ; 2. Index the 6 rarest tokens (2 <= Freq <= MaxPostFreq) per unit
  ReDim UnitRareW(*Idx\UnitCount * 6 - 1)
  For uA = 0 To *Idx\UnitCount - 1
    RareCnt = 0
    StartB  = *Idx\Units(uA)\StartTok
    LenB    = *Idx\Units(uA)\TokLen
    For i = 0 To LenB - 1
      w    = *Idx\TokWord(StartB + i)
      Freq = *Idx\WordFreq(w)
      If Freq < 2 Or Freq > MaxPostFreq : Continue : EndIf
      For k = 0 To RareCnt - 1
        If RareTmpW(k) = w : w = 0 : Break : EndIf
      Next
      If w = 0 : Continue : EndIf
      If RareCnt < 6
        RareTmpW(RareCnt) = w : RareTmpF(RareCnt) = Freq : RareCnt + 1
      Else
        MaxSlot = 0 : MaxSlotFreq = RareTmpF(0)
        For k = 1 To 5
          If RareTmpF(k) > MaxSlotFreq : MaxSlot = k : MaxSlotFreq = RareTmpF(k) : EndIf
        Next
        If Freq < MaxSlotFreq : RareTmpW(MaxSlot) = w : RareTmpF(MaxSlot) = Freq : EndIf
      EndIf
    Next
    For k = 0 To RareCnt - 1
      w = RareTmpW(k)
      UnitRareW(uA * 6 + k) = w
      If PostCount > ArraySize(Postings()) : ReDim Postings(PostCount * 2 + 4096) : EndIf
      Postings(PostCount)\SeedIdx = uA
      Postings(PostCount)\NextIdx = WordPostHead(w)
      WordPostHead(w) = PostCount
      PostCount + 1
    Next
  Next
  ProcedureReturn *Idx\UnitCount
EndProcedure
;
Structure RD_ZoneNode
  BlockIdx.i
  StartTok.i
  TokLen.i
  Line1.i     ; First source line of this zone (used to list all cluster sites in reports)
  Line2.i     ; Last source line of this zone
  Parent.i    ; Union-Find parent index
  Size.i      ; Number of distinct overlapping zones in this connected component
EndStructure
;
Procedure.i RD_IsZoneExtractable(*Idx.RD_Index, StartTok, TokLen)
  ;
  ; Role: Checks whether the token span [StartTok, StartTok+TokLen-1] has balanced control-flow
  ;       blocks and no uncontained early exits (ProcedureReturn, or Break/Continue outside a loop).
  ;
  Protected i, wf, Fam
  Protected Dim D.i(5)
  ;
  For i = 0 To TokLen - 1
    wf = *Idx\WordFlags(*Idx\TokWord(StartTok + i))
    If (wf & #RD_WF_CtrlMask) = 0 : Continue : EndIf
    If wf = #RD_WF_ProcRet
      ; Reject mid-block returns, but allow a trailing ProcedureReturn at top-level depth
      If D(0) + D(1) + D(2) + D(3) + D(4) + D(5) > 0 Or i < TokLen - 6 : ProcedureReturn #False : EndIf
    ElseIf wf = #RD_WF_LoopExit
      If D(2) + D(3) + D(4) <= 0 : ProcedureReturn #False : EndIf
    Else
      Fam = (wf & $07) - 1
      If wf & #RD_WF_Open
        D(Fam) + 1
      ElseIf wf & #RD_WF_Close
        D(Fam) - 1
        If D(Fam) < 0 : ProcedureReturn #False : EndIf
      ElseIf D(Fam) <= 0
        ProcedureReturn #False
      EndIf
    EndIf
  Next
  ProcedureReturn Bool(D(0) + D(1) + D(2) + D(3) + D(4) + D(5) = 0)
EndProcedure
;
Procedure.s RD_FormatZone(*Idx.RD_Index, BlockIdx, Line1, Line2)
  ;
  ; Role: Formats a block location as 'FileName : DisplayName [L.Line1..Line2]'.
  ;
  ProcedureReturn GetFilePart(*Idx\Blocks(BlockIdx)\FileName) + " : " +
                  *Idx\Blocks(BlockIdx)\DisplayName +
                  " [L." + Str(Line1) + ".." + Str(Line2) + "]"
EndProcedure
;
Procedure RD_ComputeProfitability(*Idx.RD_Index, List Matches.RD_Match())
  ;
  ; Role: Evaluates whether each redundancy pair is worth refactoring into a shared helper:
  ;       1. Groups overlapping zones via Union-Find to determine cluster multiplicity (N).
  ;       2. Computes DiffVars, IsUI, extractability, and net line gain:
  ;            EstGain = (N - 1) * AvgLines - 7.0 - N - Penalty - DiffVars
  ;       3. Collects extra cluster site locations into ClusterSites when N > 2.
  ;
  Protected Dim Zones.RD_ZoneNode(127)
  Protected Dim MatchZoneA.i(ListSize(Matches()))
  Protected Dim MatchZoneB.i(ListSize(Matches()))
  Protected Dim TokStamp.i(*Idx\WordCount)
  Protected Dim TokMask.b(*Idx\WordCount)
  Protected ZoneCnt, mIdx, Side, Blk, STok, TLen, L1, L2, MinLen, z, zIdx, zA, zB, rA, rB, N
  Protected Stamp, t, wID, DiffCnt, UiHits
  Protected AvgLines.f, Penalty.f
  Protected Sites$
  ;
  If ListSize(Matches()) = 0 : ProcedureReturn : EndIf
  ;
  ; 1. Build connected components across overlapping zones to estimate cluster size N
  ForEach Matches()
    For Side = 0 To 1
      If Side = 0
        Blk = Matches()\BlockA : STok = Matches()\StartTokA : TLen = Matches()\TokLenA : L1 = Matches()\LineA1 : L2 = Matches()\LineA2
      Else
        Blk = Matches()\BlockB : STok = Matches()\StartTokB : TLen = Matches()\TokLenB : L1 = Matches()\LineB1 : L2 = Matches()\LineB2
      EndIf
      zIdx = -1
      For z = 0 To ZoneCnt - 1
        If Zones(z)\BlockIdx = Blk
          MinLen = TLen : If Zones(z)\TokLen < MinLen : MinLen = Zones(z)\TokLen : EndIf
          If RD_SpanOverlap(STok, TLen, Zones(z)\StartTok, Zones(z)\TokLen) >= MinLen / 2 : zIdx = z : Break : EndIf
        EndIf
      Next
      If zIdx < 0
        zIdx = ZoneCnt
        If zIdx > ArraySize(Zones()) : ReDim Zones(zIdx * 2 + 64) : EndIf
        Zones(zIdx)\BlockIdx = Blk : Zones(zIdx)\StartTok = STok : Zones(zIdx)\TokLen = TLen
        Zones(zIdx)\Line1 = L1 : Zones(zIdx)\Line2 = L2 : Zones(zIdx)\Parent = zIdx : Zones(zIdx)\Size = 1
        ZoneCnt + 1
      EndIf
      If Side = 0 : zA = zIdx : Else : zB = zIdx : EndIf
    Next
    MatchZoneA(mIdx) = zA : MatchZoneB(mIdx) = zB
    rA = zA : While Zones(rA)\Parent <> rA : rA = Zones(rA)\Parent : Wend
    rB = zB : While Zones(rB)\Parent <> rB : rB = Zones(rB)\Parent : Wend
    If rA <> rB : Zones(rB)\Parent = rA : Zones(rA)\Size + Zones(rB)\Size : EndIf
    mIdx + 1
  Next
  ; Flatten Union-Find pointers to roots once so step 2 reads component roots in O(1)
  For z = 0 To ZoneCnt - 1
    rA = z : While Zones(rA)\Parent <> rA : rA = Zones(rA)\Parent : Wend
    Zones(z)\Parent = rA
  Next
  ;
  ; 2. Compute extractability, token divergence/UI flags, net gain, and extra cluster sites
  mIdx = 0
  ForEach Matches()
    rA = Zones(MatchZoneA(mIdx))\Parent
    N  = Zones(rA)\Size : If N < 2 : N = 2 : EndIf
    Matches()\ClusterID   = rA
    Matches()\ClusterSize = N
    Matches()\Extractable = Bool(RD_IsZoneExtractable(*Idx, Matches()\StartTokA, Matches()\TokLenA) And
                                 RD_IsZoneExtractable(*Idx, Matches()\StartTokB, Matches()\TokLenB))
    ;
    ; Measure symmetric token divergence (DiffVars) and UI gadget density via timestamped arrays
    Stamp = mIdx + 1 : DiffCnt = 0 : UiHits = 0
    For t = 0 To Matches()\TokLenA - 1
      wID = *Idx\TokWord(Matches()\StartTokA + t)
      If *Idx\WordFlags(wID) & #RD_WF_UI : UiHits + 1 : EndIf
      If TokStamp(wID) <> Stamp : TokStamp(wID) = Stamp : TokMask(wID) = 1 : DiffCnt + 1 : EndIf
    Next
    For t = 0 To Matches()\TokLenB - 1
      wID = *Idx\TokWord(Matches()\StartTokB + t)
      If TokStamp(wID) <> Stamp
        TokStamp(wID) = Stamp : TokMask(wID) = 2 : DiffCnt + 1
      ElseIf TokMask(wID) = 1
        TokMask(wID) = 3 : DiffCnt - 1
      EndIf
    Next
    Matches()\DiffVars = (DiffCnt + 1) / 2
    Matches()\IsUI     = Bool(UiHits >= 3)
    ;
    AvgLines = ((Matches()\LineA2 - Matches()\LineA1 + 1) + (Matches()\LineB2 - Matches()\LineB1 + 1)) * 0.5
    Penalty  = (1.0 - Matches()\Score) * AvgLines
    Matches()\EstGain = Round((N - 1) * AvgLines - 7.0 - N - Penalty - Matches()\DiffVars, #PB_Round_Nearest)
    ;
    Sites$ = ""
    If N > 2
      For z = 0 To ZoneCnt - 1
        If z <> MatchZoneA(mIdx) And z <> MatchZoneB(mIdx) And Zones(z)\Parent = rA
          If Sites$ <> "" : Sites$ + ", " : EndIf
          Sites$ + RD_FormatZone(*Idx, Zones(z)\BlockIdx, Zones(z)\Line1, Zones(z)\Line2)
        EndIf
      Next
    EndIf
    Matches()\ClusterSites = Sites$
    mIdx + 1
  Next
EndProcedure
;
Procedure.s RD_FormatGain(*M.RD_Match)
  ;
  ; Role: Formats estimated compactness gain and cluster multiplicity for UI and text reports.
  ;
  Protected Out$
  ;
  If *M\Extractable = #False : ProcedureReturn "No" : EndIf
  If *M\EstGain > 0 : Out$ = "+" : EndIf
  Out$ + Str(*M\EstGain) + "L"
  If *M\ClusterSize > 2 : Out$ + " (x" + Str(*M\ClusterSize) + ")" : EndIf
  ProcedureReturn Out$
EndProcedure
;
Procedure.i RD_AreAntonymNames(Map ToksA.f(), Map ToksB.f())
  ;
  ; Role: Returns #True when two procedure names form an antonym/mirror pair (e.g. Add/Remove, Save/Restore),
  ;       preventing complementary operations in the same domain from being flagged as pure semantic duplicates.
  ;
  Static Pairs$ = "add:remove|add:del|save:restore|save:load|install:uninstall|enable:disable|show:hide|open:close|read:write|get:set|push:pop|lock:unlock|start:stop|begin:end|encode:decode|import:export|create:delete|full:relative|tolist:tostring|prev:next|first:last"
  Protected PairCnt = CountString(Pairs$, "|") + 1, i, Pair$, W1$, W2$
  ;
  For i = 1 To PairCnt
    Pair$ = StringField(Pairs$, i, "|")
    W1$   = StringField(Pair$, 1, ":")
    W2$   = StringField(Pair$, 2, ":")
    If (FindMapElement(ToksA(), W1$) And FindMapElement(ToksB(), W2$) And FindMapElement(ToksA(), W2$) = 0 And FindMapElement(ToksB(), W1$) = 0) Or
       (FindMapElement(ToksA(), W2$) And FindMapElement(ToksB(), W1$) And FindMapElement(ToksA(), W1$) = 0 And FindMapElement(ToksB(), W2$) = 0)
      ProcedureReturn #True
    EndIf
  Next
  ProcedureReturn #False
EndProcedure
;
Procedure RD_ResolveMatchCoords(*Idx.RD_Index, *M.RD_Match)
  ;
  ; Role: Resolves character positions and 1-based source line numbers for both sides of a match
  ;       from its tokenized span bounds.
  ;
  Protected *BufA.String, *BufB.String
  ;
  *M\StartPosA = *Idx\TokPos(*M\StartTokA)
  *M\EndPosA   = *Idx\TokPos(*M\StartTokA + *M\TokLenA - 1)
  *M\StartPosB = *Idx\TokPos(*M\StartTokB)
  *M\EndPosB   = *Idx\TokPos(*M\StartTokB + *M\TokLenB - 1)
  *BufA = GetPointedCodeFromFile(*Idx\Blocks(*M\BlockA)\FileName, #False)
  *BufB = GetPointedCodeFromFile(*Idx\Blocks(*M\BlockB)\FileName, #False)
  If *BufA
    *M\LineA1 = GetNoLineFromStrAndPos(*BufA, *M\StartPosA)
    *M\LineA2 = GetNoLineFromStrAndPos(*BufA, *M\EndPosA)
  EndIf
  If *BufB
    *M\LineB1 = GetNoLineFromStrAndPos(*BufB, *M\StartPosB)
    *M\LineB2 = GetNoLineFromStrAndPos(*BufB, *M\EndPosB)
  EndIf
EndProcedure
;
Procedure RD_CollectSemHits(CurBlk, Map Toks.f(), Map DF.i(), Prefix$, Map PostHead.i(), Array Postings.RD_PostEntry(1), *PostCnt.Integer, Array CandHits.i(1), Array CandList.i(1), *CandCnt.Integer)
  ;
  ; Role: Accumulates shared informative token counts (2 <= DF <= TotalN/4) against earlier blocks
  ;       via a single-pass inverted index, then prepends 'CurBlk' to each token's posting list.
  ;
  Protected Key$, Tok$, pIdx, OtherBlk
  ;
  ForEach Toks()
    If Toks() <= 0.0 : Continue : EndIf
    Tok$ = MapKey(Toks())
    If FindMapElement(DF(), Tok$) = 0 Or DF() < 2 : Continue : EndIf
    Key$ = Prefix$ + Tok$
    If *PostCnt\i > ArraySize(Postings()) : ReDim Postings(*PostCnt\i * 2 + 2048) : EndIf
    If FindMapElement(PostHead(), Key$)
      pIdx = PostHead() - 1
      Postings(*PostCnt\i)\NextIdx = pIdx
      PostHead() = *PostCnt\i + 1
      While pIdx >= 0
        OtherBlk = Postings(pIdx)\SeedIdx
        If CandHits(OtherBlk) = 0 : CandList(*CandCnt\i) = OtherBlk : *CandCnt\i + 1 : EndIf
        CandHits(OtherBlk) + 1
        pIdx = Postings(pIdx)\NextIdx
      Wend
    Else
      Postings(*PostCnt\i)\NextIdx = -1
      PostHead(Key$) = *PostCnt\i + 1
    EndIf
    Postings(*PostCnt\i)\SeedIdx = CurBlk
    *PostCnt\i + 1
  Next
EndProcedure
;
Procedure RD_MergeSemanticOverlaps(*Idx.RD_Index, *Cfg.RD_Config, List Matches.RD_Match())
  ;
  ; Role: Detects semantic (Name + Role/Desc + AST Callees) overlaps across all indexed blocks
  ;       using PBB_ToolsHelper's shared semantic index. Boosts existing lexical matches and appends pure hits.
  ;
  Protected SemIdx.PBBTH_SemIndex
  Protected NewMap LexPairMap.i()
  Protected NewMap SemPostHead.i()
  Protected TotalN = *Idx\BlockCount, i, j, sIdx, SharedTot, MinL, TokSum, MinTok, Lcs, PostCnt, CandCnt, cIdx, Hits
  Protected HasUndoc.b
  Protected Dim BlockSemIdx.i(TotalN - 1)
  Protected Dim Postings.RD_PostEntry(4095)
  Protected Dim CandHits.i(TotalN - 1)
  Protected Dim CandList.i(TotalN - 1)
  Protected SemMin.f, SemScore.f, Boosted.f, LexSim.f
  Protected PairKey$
  ;
  If TotalN < 2 : ProcedureReturn : EndIf
  SemMin = *Cfg\MinScorePct / 100.0
  If SemMin < 0.35 : SemMin = 0.35 : ElseIf SemMin > 0.90 : SemMin = 0.90 : EndIf
  ;
  PBBTH_BuildSemIndex(@SemIdx, *Cfg\SkipStandaloneFiles)
  For i = 0 To TotalN - 1
    If FindMapElement(SemIdx\IdToIdx(), Str(*Idx\Blocks(i)\ElemFixedID))
      BlockSemIdx(i) = SemIdx\IdToIdx()
      If SemIdx\Entries(BlockSemIdx(i))\TotalDescW = 0.0 : HasUndoc = #True : EndIf
    Else
      BlockSemIdx(i) = -1
    EndIf
  Next
  ;
  ; Fast path for BoostOnly: score existing Matches() directly without scanning candidate pairs
  If *Cfg\IncludeSemantic = #RD_Sem_BoostOnly
    ForEach Matches()
      SemScore = PBBTH_CalcSemSimilarity(@SemIdx, BlockSemIdx(Matches()\BlockA), BlockSemIdx(Matches()\BlockB), @SharedTot)
      If SemScore > 1.0 : SemScore = 1.0 : EndIf
      If SemScore >= SemMin And SharedTot >= 2
        Boosted = Matches()\Score + 0.15 * SemScore : If Boosted > 1.0 : Boosted = 1.0 : EndIf
        Matches()\Score = Boosted : Matches()\SemTag = "Lex+Sem"
      EndIf
    Next
    ProcedureReturn
  EndIf
  ;
  ; 1. Index existing lexical matches by (BlockA:BlockB) so semantic hits can boost them in O(1)
  ForEach Matches()
    If Matches()\BlockA <= Matches()\BlockB : PairKey$ = Str(Matches()\BlockA) + ":" + Str(Matches()\BlockB) : Else : PairKey$ = Str(Matches()\BlockB) + ":" + Str(Matches()\BlockA) : EndIf
    If FindMapElement(LexPairMap(), PairKey$) = 0 : LexPairMap(PairKey$) = @Matches() : EndIf
  Next
  ;
  ; 2. Candidate-filtered semantic comparison via inverted index (only pairs sharing >= 2 informative tokens)
  For j = 0 To TotalN - 1
    If (j & 31) = 0 And SendPipeKeepAlive() = #False : ProcedureReturn : EndIf
    sIdx = BlockSemIdx(j)
    If sIdx < 0 : Continue : EndIf
    CandCnt = 0
    RD_CollectSemHits(j, SemIdx\Entries(sIdx)\NameToks(), SemIdx\NameDF(), "n", SemPostHead(), Postings(), @PostCnt, CandHits(), CandList(), @CandCnt)
    RD_CollectSemHits(j, SemIdx\Entries(sIdx)\DescToks(), SemIdx\DescDF(), "d", SemPostHead(), Postings(), @PostCnt, CandHits(), CandList(), @CandCnt)
    If HasUndoc : RD_CollectSemHits(j, SemIdx\Entries(sIdx)\CallToks(), SemIdx\CallDF(), "c", SemPostHead(), Postings(), @PostCnt, CandHits(), CandList(), @CandCnt) : EndIf
    For cIdx = 0 To CandCnt - 1
      i = CandList(cIdx) : Hits = CandHits(i) : CandHits(i) = 0
      If Hits < 2 : Continue : EndIf
      If *Cfg\IgnoreCrossExternal And *Idx\Blocks(i)\IsExternal And *Idx\Blocks(j)\IsExternal
        If *Idx\Blocks(i)\FileName <> *Idx\Blocks(j)\FileName : Continue : EndIf
      EndIf
      SemScore = PBBTH_CalcSemSimilarity(@SemIdx, BlockSemIdx(i), sIdx, @SharedTot)
      If SemScore > 1.0 : SemScore = 1.0 : EndIf
      If SemScore < SemMin Or SharedTot < 2 : Continue : EndIf
      If MapSize(LexPairMap()) > 0 And FindMapElement(LexPairMap(), Str(i) + ":" + Str(j))
        ChangeCurrentElement(Matches(), LexPairMap())
        Boosted = Matches()\Score + 0.15 * SemScore : If Boosted > 1.0 : Boosted = 1.0 : EndIf
        Matches()\Score = Boosted : Matches()\SemTag = "Lex+Sem"
      Else
        If RD_AreAntonymNames(SemIdx\Entries(BlockSemIdx(i))\NameToks(), SemIdx\Entries(sIdx)\NameToks()) : Continue : EndIf
        TokSum = *Idx\Blocks(i)\TokCount + *Idx\Blocks(j)\TokCount
        MinTok = *Idx\Blocks(i)\TokCount : If *Idx\Blocks(j)\TokCount < MinTok : MinTok = *Idx\Blocks(j)\TokCount : EndIf
        If TokSum <= 0 Or MinTok * 8 < TokSum : Continue : EndIf
        Lcs = RD_BandedLCS(*Idx, *Idx\Blocks(i)\StartTok, *Idx\Blocks(i)\TokCount, *Idx\Blocks(j)\StartTok, *Idx\Blocks(j)\TokCount, 0.25)
        LexSim = (2.0 * Lcs) / TokSum
        If LexSim < 0.25 : Continue : EndIf
        AddElement(Matches())
        Matches()\BlockA    = i : Matches()\BlockB = j
        Matches()\StartTokA = *Idx\Blocks(i)\StartTok : Matches()\StartTokB = *Idx\Blocks(j)\StartTok
        Matches()\TokLenA   = *Idx\Blocks(i)\TokCount : Matches()\TokLenB   = *Idx\Blocks(j)\TokCount : Matches()\TokLen = MinTok
        RD_ResolveMatchCoords(*Idx, @Matches())
        Matches()\Score     = SemScore : Matches()\ClusterID = -ListSize(Matches()) : Matches()\ClusterSize = 2 : Matches()\Extractable = #True
        MinL = *Idx\Blocks(i)\LineCount : If *Idx\Blocks(j)\LineCount < MinL : MinL = *Idx\Blocks(j)\LineCount : EndIf
        Matches()\EstGain = Round(MinL * LexSim - 7.0, #PB_Round_Nearest) : Matches()\SemTag = "Sem"
      EndIf
    Next
  Next
EndProcedure
;
Procedure RD_FinalizeMatches(*Idx.RD_Index, *Cfg.RD_Config, List RawMatches.RD_Match(), List Matches.RD_Match())
  ;
  ; Role: Deduplicates raw matches, resolves source line numbers, computes profitability,
  ;       and applies optional gain filtering and cluster deduplication.
  ;
  Protected MaxRes, MaxPerPair, Overlaps
  Protected PairKey$, ClustKey$
  Protected NewMap PairCount.i()
  Protected NewMap SeenCluster.i()
  ;
  If ListSize(RawMatches()) = 0 And *Cfg\IncludeSemantic = #RD_Sem_Off : ProcedureReturn : EndIf
  If ListSize(RawMatches()) > 0
    MaxPerPair = *Cfg\MaxPerBlockPair
    MaxRes     = *Cfg\MaxResults
    If MaxRes <= 0 : MaxRes = 200 : EndIf
    SortStructuredList(RawMatches(), #PB_Sort_Descending, OffsetOf(RD_Match\RankMetric), #PB_Float)
    ;
    ForEach RawMatches()
      If ListSize(Matches()) >= MaxRes : Break : EndIf
      PairKey$ = Str(RawMatches()\BlockA) + ":" + Str(RawMatches()\BlockB)
      If MaxPerPair > 0 And PairCount(PairKey$) >= MaxPerPair : Continue : EndIf
      Overlaps = #False
      ForEach Matches()
        If Matches()\BlockA = RawMatches()\BlockA And Matches()\BlockB = RawMatches()\BlockB
          If RD_SpanOverlap(RawMatches()\StartTokA, RawMatches()\TokLenA, Matches()\StartTokA, Matches()\TokLenA) >= RawMatches()\TokLenA / 2 And
             RD_SpanOverlap(RawMatches()\StartTokB, RawMatches()\TokLenB, Matches()\StartTokB, Matches()\TokLenB) >= RawMatches()\TokLenB / 2
            Overlaps = #True : Break
          EndIf
        ElseIf Matches()\BlockA = RawMatches()\BlockB And Matches()\BlockB = RawMatches()\BlockA
          If RD_SpanOverlap(RawMatches()\StartTokA, RawMatches()\TokLenA, Matches()\StartTokB, Matches()\TokLenB) >= RawMatches()\TokLenA / 2 And
             RD_SpanOverlap(RawMatches()\StartTokB, RawMatches()\TokLenB, Matches()\StartTokA, Matches()\TokLenA) >= RawMatches()\TokLenB / 2
            Overlaps = #True : Break
          EndIf
        EndIf
      Next
      If Overlaps : Continue : EndIf
      PairCount(PairKey$) + 1
      LastElement(Matches())
      AddElement(Matches())
      CopyStructure(@RawMatches(), @Matches(), RD_Match)
      RD_ResolveMatchCoords(*Idx, @Matches())
    Next
    RD_ComputeProfitability(*Idx, Matches())
  EndIf
  If *Cfg\IncludeSemantic
    RD_MergeSemanticOverlaps(*Idx, *Cfg, Matches())
  EndIf
  If *Cfg\FilterByGain
    ForEach Matches()
      If Matches()\Extractable = #False Or Matches()\EstGain <= 0
        DeleteElement(Matches())
      EndIf
    Next
    SortStructuredList(Matches(), #PB_Sort_Descending, OffsetOf(RD_Match\EstGain), #PB_Integer)
    ; Keep only the highest-gain representative per cluster
    ForEach Matches()
      ClustKey$ = Str(Matches()\ClusterID)
      If FindMapElement(SeenCluster(), ClustKey$)
        DeleteElement(Matches())
      Else
        SeenCluster(ClustKey$) = 1
      EndIf
    Next
  Else
    SortStructuredList(Matches(), #PB_Sort_Descending, OffsetOf(RD_Match\Score), #PB_Float)
  EndIf
EndProcedure
;
Procedure RD_FindRedundancies(*Idx.RD_Index, *Cfg.RD_Config, List Matches.RD_Match())
  ;
  ; Role: Extracts balanced syntactic units, pre-filters candidate pairs via rare-token inverted
  ;       index, scores them with banded LCS, and finalizes profitability/deduplication.
  ;
  Protected MinWin, UnitCount, uA, uB, k, w, pIdx, CandCnt, cIdx
  Protected StartA, StartB, LenA, LenB, MinL, LcsLen
  Protected MinScore.f, CurScore.f
  Protected Dim WordPostHead.i(*Idx\WordCount)
  Protected Dim Postings.RD_PostEntry(4095)
  Protected Dim UnitRareW.i(0)
  Protected Dim CandStamp.i(0)
  Protected Dim CandHits.i(0)
  Protected Dim CandList.i(255)
  Protected NewList RawMatches.RD_Match()
  ;
  ClearList(Matches())
  If *Idx\BlockCount = 0 : ProcedureReturn : EndIf
  ;
  If *Cfg\IncludeSemantic <> #RD_Sem_Only
    MinWin    = *Cfg\MinWindow : If MinWin < 8 : MinWin = 8 : EndIf
    MinScore  = *Cfg\MinScorePct / 100.0
    UnitCount = RD_BuildUnitIndex(*Idx, MinWin, 120, WordPostHead(), Postings(), UnitRareW())
  EndIf
  If UnitCount >= 2
    ReDim CandStamp(UnitCount - 1)
    ReDim CandHits(UnitCount - 1)
    For uA = 0 To UnitCount - 1
    If (uA & 15) = 0 And SendPipeKeepAlive() = #False : ProcedureReturn : EndIf
    CandCnt = 0
    For k = 0 To 5
      w = UnitRareW(uA * 6 + k)
      If w = 0 : Break : EndIf
      pIdx = WordPostHead(w)
      While pIdx >= 0
        uB = Postings(pIdx)\SeedIdx
        If uB > uA
          If CandStamp(uB) <> uA + 1
            CandStamp(uB) = uA + 1 : CandHits(uB) = 1
            If CandCnt > ArraySize(CandList()) : ReDim CandList(CandCnt * 2 + 128) : EndIf
            CandList(CandCnt) = uB : CandCnt + 1
          Else
            CandHits(uB) + 1
          EndIf
        EndIf
        pIdx = Postings(pIdx)\NextIdx
      Wend
    Next
    ;
    StartA = *Idx\Units(uA)\StartTok : LenA = *Idx\Units(uA)\TokLen
    For cIdx = 0 To CandCnt - 1
      uB = CandList(cIdx)
      If CandHits(uB) < 2 : Continue : EndIf
      StartB = *Idx\Units(uB)\StartTok : LenB = *Idx\Units(uB)\TokLen
      ; Skip overlapping or nested units inside the same procedure
      If *Idx\Units(uA)\BlockIdx = *Idx\Units(uB)\BlockIdx
        If StartA < StartB + LenB And StartB < StartA + LenA : Continue : EndIf
      EndIf
      If *Cfg\IgnoreCrossExternal And *Idx\Blocks(*Idx\Units(uA)\BlockIdx)\IsExternal And *Idx\Blocks(*Idx\Units(uB)\BlockIdx)\IsExternal
        If *Idx\Blocks(*Idx\Units(uA)\BlockIdx)\FileName <> *Idx\Blocks(*Idx\Units(uB)\BlockIdx)\FileName : Continue : EndIf
      EndIf
      If LenA <= LenB : MinL = LenA : Else : MinL = LenB : EndIf
      If (2.0 * MinL) / (LenA + LenB) < MinScore : Continue : EndIf
      ;
      LcsLen   = RD_BandedLCS(*Idx, StartA, LenA, StartB, LenB, MinScore)
      CurScore = (2.0 * LcsLen) / (LenA + LenB)
      If CurScore < MinScore : Continue : EndIf
      ;
      AddElement(RawMatches())
      RawMatches()\BlockA     = *Idx\Units(uA)\BlockIdx
      RawMatches()\BlockB     = *Idx\Units(uB)\BlockIdx
      RawMatches()\StartTokA  = StartA
      RawMatches()\StartTokB  = StartB
      RawMatches()\TokLen     = MinL
      RawMatches()\TokLenA    = LenA
      RawMatches()\TokLenB    = LenB
      RawMatches()\Score      = CurScore
      RawMatches()\RankMetric = CurScore * MinL
      Next
    Next
  EndIf
  ;
  RD_FinalizeMatches(*Idx, *Cfg, RawMatches(), Matches())
EndProcedure
;
Procedure.s RD_FormatMatchesReport(*Idx.RD_Index, *Cfg.RD_Config, List Matches.RD_Match())
  ;
  ; Role: Formats detected redundancy pairs and active engine settings into a plain-text report
  ;       directly from engine structures without any UI dependency.
  ;
  Protected Report$, UiTag$
  Protected PairIdx
  ;
  If *Cfg\IncludeSemantic = #RD_Sem_Only
    Report$ = "Redundancy Report | Mode=SemOnly"
  Else
    Report$ = "Redundancy Report | Window=" + Str(*Cfg\MinWindow)
  EndIf
  Report$ + " MinScore=" + Str(*Cfg\MinScorePct) + "%" +
            " NormLit=" + Str(*Cfg\NormalizeLit) +
            " SkipDecl=" + Str(*Cfg\SkipVarDecls) +
            " NoCrossExt=" + Str(*Cfg\IgnoreCrossExternal) +
            " NoStandalone=" + Str(*Cfg\SkipStandaloneFiles) +
            " FilterGain=" + Str(*Cfg\FilterByGain) +
            " MaxPair=" + Str(*Cfg\MaxPerBlockPair) +
            " | " + Str(ListSize(Matches())) + " pair(s)" + #CRLF$
  ;
  ForEach Matches()
    PairIdx + 1
    UiTag$ = ""
    If Matches()\SemTag <> "" : UiTag$ + " | " + Matches()\SemTag : EndIf
    If Matches()\IsUI : UiTag$ + " | UI" : EndIf
    Report$ + Str(PairIdx) + ". " +
              Str(Int(Matches()\Score * 100.0 + 0.5)) + "% [" +
              Str(Matches()\TokLen) + " tok | Diff:" + Str(Matches()\DiffVars) + UiTag$ +
              " | Gain:" + RD_FormatGain(@Matches()) + "] | " +
              RD_FormatZone(*Idx, Matches()\BlockA, Matches()\LineA1, Matches()\LineA2) + " <-> " +
              RD_FormatZone(*Idx, Matches()\BlockB, Matches()\LineB1, Matches()\LineB2) + #CRLF$
    If Matches()\ClusterSites <> ""
      Report$ + "   + also in: " + Matches()\ClusterSites + #CRLF$
    EndIf
  Next
  ProcedureReturn Report$
EndProcedure
;
; ===============================================================================
; 3. TEST UI & TOOL REGISTRATION (EASILY DETACHABLE FROM ENGINE ABOVE)
; ===============================================================================
;
Structure RD_Gadgets
  Window.i
  ; Keep LblStatus..BtnLocB contiguous for PBBTH_ApplyDialogTheme()
  LblStatus.i
  BtnPrefs.i
  LstMatches.i
  LblZoneA.i
  LblZoneB.i
  EdZoneA.i
  EdZoneB.i
  BtnLocA.i
  BtnCopy.i
  BtnLocB.i
  OldProcA.i
  OldProcB.i
  SyncingScroll.i
  MenuCopy.i
EndStructure
;
Global RD_GD.RD_Gadgets
;
Global RD_Idx.RD_Index, RD_Cfg.RD_Config
Global NewList RD_Matches.RD_Match()
RD_GD\Window = #PB_Ignore
;
RD_GD\MenuCopy = #PB_Ignore
;
Procedure.s RD_ExtractLineRange(FileName$, StartPos, EndPos)
  ;
  ; Role: Extracts full source lines covering [StartPos, EndPos] from PBBrowser's in-memory buffer,
  ;       strips common leading spaces across non-blank lines, and converts breaks to CRLF.
  ;
  Protected *Buf.String = GetPointedCodeFromFile(FileName$, #False)
  Protected *Base, *PStart.Character, *PEnd.Character, *Limit.Character
  Protected MinIndent = -1, Indent, i
  Protected Slice$, Line$, Trimmed$
  ;
  If *Buf = 0 Or *Buf\s = "" Or StartPos < 1 : ProcedureReturn "" : EndIf
  *Base   = @*Buf\s
  *Limit  = PosToChar(*Base, Len(*Buf\s))
  *PStart = PosToChar(*Base, StartPos)
  If *PStart > *Limit : ProcedureReturn "" : EndIf
  *PEnd = PosToChar(*Base, EndPos)
  If *PEnd > *Limit : *PEnd = *Limit : EndIf
  While *PStart > *Base And PeekC(*PStart - SizeOf(Character)) <> #CR
    *PStart - SizeOf(Character)
  Wend
  While *PEnd < *Limit And *PEnd\c <> #CR And *PEnd\c <> 0
    *PEnd + SizeOf(Character)
  Wend
  Slice$ = PeekS(*PStart, ComputeLenFromChars(*PStart, *PEnd))
  For i = 1 To CountString(Slice$, #CR$) + 1
    Line$    = StringField(Slice$, i, #CR$)
    Trimmed$ = LTrim(Line$)
    If Trimmed$ <> ""
      Indent = Len(Line$) - Len(Trimmed$)
      If MinIndent < 0 Or Indent < MinIndent : MinIndent = Indent : EndIf
      If MinIndent = 0 : Break : EndIf
    EndIf
  Next
  If MinIndent > 0
    Slice$ = Mid(ReplaceString(#CR$ + Slice$, #CR$ + Space(MinIndent), #CR$), 2)
  EndIf
  ProcedureReturn ReplaceString(Slice$, #CR$, #CRLF$)
EndProcedure
;
Procedure RD_RunAndPopulate(*GD.RD_Gadgets, *Idx.RD_Index, *Cfg.RD_Config, List Matches.RD_Match())
  ;
  ; Role: Runs tokenization and redundancy detection using '*Cfg', times both stages in
  ;       milliseconds, and populates the results ListIconGadget.
  ;
  Protected t0, t1, t2
  Protected Row$, Status$
  ;
  SetGadgetText(*GD\LblStatus, GetTextFromCatalogPB("RD_Analyzing"))
  UpdateWindow_(GadgetID(*GD\LblStatus))
  ;
  t0 = ElapsedMilliseconds()
  RD_TokenizeProject(*Idx, *Cfg)
  t1 = ElapsedMilliseconds()
  RD_FindRedundancies(*Idx, *Cfg, Matches())
  t2 = ElapsedMilliseconds()
  ;
  ClearGadgetItems(*GD\LstMatches)
  SetGadgetText(*GD\EdZoneA, "")
  SetGadgetText(*GD\EdZoneB, "")
  SetGadgetText(*GD\LblZoneA, GetTextFromCatalogPB("RD_ZoneA"))
  SetGadgetText(*GD\LblZoneB, GetTextFromCatalogPB("RD_ZoneB"))
  DisableGadget(*GD\BtnLocA, #True)
  DisableGadget(*GD\BtnLocB, #True)
  ;
  ForEach Matches()
    Row$ = Str(Int(Matches()\Score * 100.0 + 0.5)) + "%" + #LF$ +
           Str(Matches()\TokLen) + #LF$ +
           RD_FormatGain(@Matches())
    If Matches()\SemTag <> "" : Row$ + " [" + Matches()\SemTag + "]" : EndIf
    Row$ + #LF$ +
           RD_FormatZone(*Idx, Matches()\BlockA, Matches()\LineA1, Matches()\LineA2) + #LF$ +
           RD_FormatZone(*Idx, Matches()\BlockB, Matches()\LineB1, Matches()\LineB2)
    AddGadgetItem(*GD\LstMatches, -1, Row$)
  Next
  ;
  Status$ = GetTextFromCatalogPB("RD_StatusSummary")
  Status$ = ReplaceString(Status$, "%1", Str(*Idx\BlockCount))
  Status$ = ReplaceString(Status$, "%2", Str(*Idx\TokCount))
  Status$ = ReplaceString(Status$, "%3", Str(*Idx\WordCount))
  Status$ = ReplaceString(Status$, "%4", Str(ListSize(Matches())))
  Status$ = ReplaceString(Status$, "%5", Str(t1 - t0))
  Status$ = ReplaceString(Status$, "%6", Str(t2 - t1))
  SetGadgetText(*GD\LblStatus, Status$)
EndProcedure
;
Procedure.i RD_SyncScrollCallback(hWnd, Msg, wParam, lParam)
  ;
  ; Role: Mirrors vertical and horizontal scroll position between EdZoneA and EdZoneB
  ;       via EM_GETSCROLLPOS / EM_SETSCROLLPOS while guarding against feedback loops.
  ;
  Protected OldProc, PeerHWnd, Res, TrackScroll
  Protected PtBefore.POINT, PtAfter.POINT
  ;
  If hWnd = GadgetID(RD_GD\EdZoneA)
    OldProc  = RD_GD\OldProcA
    PeerHWnd = GadgetID(RD_GD\EdZoneB)
  Else
    OldProc  = RD_GD\OldProcB
    PeerHWnd = GadgetID(RD_GD\EdZoneA)
  EndIf
  TrackScroll = Bool(RD_GD\SyncingScroll = #False And PeerHWnd And (Msg = #WM_VSCROLL Or Msg = #WM_HSCROLL Or Msg = #WM_MOUSEWHEEL Or Msg = #WM_MOUSEHWHEEL Or Msg = #WM_TIMER Or Msg = #WM_KEYDOWN))
  If TrackScroll
    SendMessage_(hWnd, #EM_GETSCROLLPOS, 0, @PtBefore)
  EndIf
  Res = CallWindowProc_(OldProc, hWnd, Msg, wParam, lParam)
  If TrackScroll
    SendMessage_(hWnd, #EM_GETSCROLLPOS, 0, @PtAfter)
    If PtAfter\x <> PtBefore\x Or PtAfter\y <> PtBefore\y
      RD_GD\SyncingScroll = #True
      SendMessage_(PeerHWnd, #EM_SETSCROLLPOS, 0, @PtAfter)
      RD_GD\SyncingScroll = #False
    EndIf
  EndIf
  ProcedureReturn Res
EndProcedure
;
Procedure RD_ResizeGadgets()
  ;
  ; Role: Resizes and repositions all RedundancyDetectorTool gadgets to match the current window size.
  ;       Called once after gadget creation and on every #PB_Event_SizeWindow via BindEvent.
  ;
  Protected W, H, M = 14, PrefW = 124, LocW = 132, CopyW = 94, AvailH, LstH, EdH, ZoneY, EdY, HalfW, ColW, BtnY
  ;
  If RD_GD\Window < 0 Or Not IsWindow(RD_GD\Window) : ProcedureReturn : EndIf
  W = WindowWidth(RD_GD\Window)
  H = WindowHeight(RD_GD\Window)
  ;
  ResizeGadget(RD_GD\LblStatus, M, 12, W - M * 2 - PrefW - 8, 20)
  ResizeGadget(RD_GD\BtnPrefs, W - M - PrefW, 8, PrefW, 26)
  ;
  AvailH = H - 126
  LstH   = Int(AvailH * 0.45)
  If LstH < 80 : LstH = 80 : EndIf
  EdH = AvailH - LstH
  If EdH < 80 : EdH = 80 : EndIf
  ;
  ResizeGadget(RD_GD\LstMatches, M, 42, W - M * 2, LstH)
  ColW = (W - M * 2 - 190) / 2
  If ColW < 80 : ColW = 80 : EndIf
  SetGadgetItemAttribute(RD_GD\LstMatches, 0, #PB_ListIcon_ColumnWidth, ColW, 3)
  SetGadgetItemAttribute(RD_GD\LstMatches, 0, #PB_ListIcon_ColumnWidth, ColW, 4)
  ;
  ZoneY = 42 + LstH + 6
  HalfW = (W - M * 3) / 2
  ResizeGadget(RD_GD\LblZoneA, M, ZoneY, HalfW, 30)
  ResizeGadget(RD_GD\LblZoneB, M * 2 + HalfW, ZoneY, HalfW, 30)
  ;
  EdY = ZoneY + 32
  ResizeGadget(RD_GD\EdZoneA, M, EdY, HalfW, EdH)
  ResizeGadget(RD_GD\EdZoneB, M * 2 + HalfW, EdY, HalfW, EdH)
  ;
  BtnY = H - 38
  ResizeGadget(RD_GD\BtnLocA, M, BtnY, LocW, 26)
  ResizeGadget(RD_GD\BtnCopy, (W - CopyW) / 2, BtnY, CopyW, 26)
  ResizeGadget(RD_GD\BtnLocB, W - M - LocW, BtnY, LocW, 26)
EndProcedure
;
Procedure RD_SyncPrefs(*Cfg.RD_Config, Save = #False)
  ;
  ; Role: Loads or saves all RedundancyDetectorTool settings (MinWindow, MinScorePct, and
  ;       the 6 filter flags) in PBBrowser's preferences file so defaults and keys stay in sync.
  ;
  Protected PrefOpen = OpenPreferencesWithPatience(PBBrowserPrefile$)
  ;
  If Save
    If PrefOpen
      WritePreferenceLong("_RD_MinWindow", *Cfg\MinWindow)
      WritePreferenceLong("_RD_MinScore", *Cfg\MinScorePct)
      WritePreferenceLong("_RD_NormLit", *Cfg\NormalizeLit)
      WritePreferenceLong("_RD_SkipDecl", *Cfg\SkipVarDecls)
      WritePreferenceLong("_RD_SkipCrossExt", *Cfg\IgnoreCrossExternal)
      WritePreferenceLong("_RD_SkipStandalone", *Cfg\SkipStandaloneFiles)
      WritePreferenceLong("_RD_FilterGain", *Cfg\FilterByGain)
      WritePreferenceLong("_RD_Semantic", *Cfg\IncludeSemantic)
      ClosePreferences()
    EndIf
  Else
    *Cfg\MinWindow           = 20
    *Cfg\MinScorePct         = 70
    *Cfg\NormalizeLit        = #True
    *Cfg\SkipVarDecls        = #True
    *Cfg\IgnoreCrossExternal = #True
    *Cfg\SkipStandaloneFiles = #True
    *Cfg\FilterByGain        = #True
    *Cfg\IncludeSemantic     = #RD_Sem_Full
    *Cfg\MaxPerBlockPair     = 2
    *Cfg\MaxResults          = 200
    If PrefOpen
      *Cfg\MinWindow           = ReadPreferenceLong("_RD_MinWindow", 20)
      *Cfg\MinScorePct         = ReadPreferenceLong("_RD_MinScore", 70)
      *Cfg\NormalizeLit        = Bool(ReadPreferenceLong("_RD_NormLit", 1))
      *Cfg\SkipVarDecls        = Bool(ReadPreferenceLong("_RD_SkipDecl", 1))
      *Cfg\IgnoreCrossExternal = Bool(ReadPreferenceLong("_RD_SkipCrossExt", 1))
      *Cfg\SkipStandaloneFiles = Bool(ReadPreferenceLong("_RD_SkipStandalone", 1))
      *Cfg\FilterByGain        = Bool(ReadPreferenceLong("_RD_FilterGain", 1))
      *Cfg\IncludeSemantic     = Bool(ReadPreferenceLong("_RD_Semantic", 1))
      ClosePreferences()
      If *Cfg\MinWindow < 8 : *Cfg\MinWindow = 8 : ElseIf *Cfg\MinWindow > 80 : *Cfg\MinWindow = 80 : EndIf
      If *Cfg\MinScorePct < 40 : *Cfg\MinScorePct = 40 : ElseIf *Cfg\MinScorePct > 99 : *Cfg\MinScorePct = 99 : EndIf
    EndIf
  EndIf
EndProcedure
;
Procedure.i RD_EditPreferences(ParentWin, *Cfg.RD_Config)
  ;
  ; Role: Opens a modal sub-dialog over 'ParentWin' to edit all RedundancyDetectorTool settings.
  ;       Disables only 'ParentWin' (keeping PBBrowser's main window disabled until the tool closes).
  ;       Returns #True when settings were accepted and at least one parameter changed.
  ;
  Protected PW = 420, PH = 256, M = 16, OX, OY, ParentWindowID, Win, Event, Accepted, Changed
  Protected NewWin, NewScore, NewNorm, NewDecl, NewCross, NewStand, NewGain, NewSem
  Protected Dim PrefG.i(11)
  ;
  ParentWindowID = ComputeWinOrigins(@OX, @OY, PW, PH, ParentWin)
  DisablePBBWindow()
  DisableWindow(ParentWin, #True)
  Win = OpenWindow(#PB_Any, OX, OY, PW, PH, GetTextFromCatalogPB("Preferences"), #PB_Window_SystemMenu | #PB_Window_Invisible, ParentWindowID)
  If Win
    ApplyDarkModeToWindow(Win)
    StickyWindow(Win, 1)
    ;
    PrefG(0)  = TextGadget(#PB_Any, M, 17, 100, 20, GetTextFromCatalogPB("RD_MinWindow"))
    PrefG(1)  = SpinGadget(#PB_Any, M + 102, 14, 58, 22, 8, 80, #PB_Spin_Numeric)
    SetGadgetState(PrefG(1), *Cfg\MinWindow)
    PrefG(2)  = TextGadget(#PB_Any, M + 186, 17, 100, 20, GetTextFromCatalogPB("RD_MinScore"))
    PrefG(3)  = SpinGadget(#PB_Any, M + 288, 14, 58, 22, 40, 99, #PB_Spin_Numeric)
    SetGadgetState(PrefG(3), *Cfg\MinScorePct)
    ;
    PrefG(4)  = CheckBoxGadget(#PB_Any, M, 48, PW - M * 2, 22, GetTextFromCatalogPB("RD_NormLit"))
    PrefG(5)  = CheckBoxGadget(#PB_Any, M, 74, PW - M * 2, 22, GetTextFromCatalogPB("RD_SkipDecl"))
    PrefG(6)  = CheckBoxGadget(#PB_Any, M, 100, PW - M * 2, 22, GetTextFromCatalogPB("RD_SkipCrossExt"))
    PrefG(7)  = CheckBoxGadget(#PB_Any, M, 126, PW - M * 2, 22, GetTextFromCatalogPB("RD_SkipStandalone"))
    PrefG(8)  = CheckBoxGadget(#PB_Any, M, 152, PW - M * 2, 22, GetTextFromCatalogPB("RD_FilterGain"))
    PrefG(9)  = CheckBoxGadget(#PB_Any, M, 178, PW - M * 2, 22, GetTextFromCatalogPB("RD_IncludeSemantic"))
    If *Cfg\NormalizeLit        : SetGadgetState(PrefG(4), #PB_Checkbox_Checked) : EndIf
    If *Cfg\SkipVarDecls        : SetGadgetState(PrefG(5), #PB_Checkbox_Checked) : EndIf
    If *Cfg\IgnoreCrossExternal : SetGadgetState(PrefG(6), #PB_Checkbox_Checked) : EndIf
    If *Cfg\SkipStandaloneFiles : SetGadgetState(PrefG(7), #PB_Checkbox_Checked) : EndIf
    If *Cfg\FilterByGain        : SetGadgetState(PrefG(8), #PB_Checkbox_Checked) : EndIf
    If *Cfg\IncludeSemantic     : SetGadgetState(PrefG(9), #PB_Checkbox_Checked) : EndIf
    ;
    PrefG(10) = ButtonGadget(#PB_Any, PW - M - 190, 214, 90, 26, "OK", #PB_Button_Default)
    PrefG(11) = ButtonGadget(#PB_Any, PW - M - 90, 214, 90, 26, GetTextFromCatalogPB("Cancel"))
    ;
    PBBTH_ApplyDialogTheme(Win, @PrefG(0), @PrefG(11))
    PBBTH_ShowModalDialog(Win, 100, 101)
    ;
    Repeat
      Event = WaitWindowEvent()
      If EventWindow() <> Win
        SetActiveWindow(Win)
      Else
        Select Event
          Case #PB_Event_CloseWindow
            Break
          Case #PB_Event_Menu
            If EventMenu() = 100 : Accepted = #True : Break : ElseIf EventMenu() = 101 : Break : EndIf
          Case #PB_Event_Gadget
            If EventGadget() = PrefG(10) : Accepted = #True : Break : ElseIf EventGadget() = PrefG(11) : Break : EndIf
        EndSelect
      EndIf
    ForEver
    ;
    If Accepted
      ; Read SpinGadget text so manually typed values confirmed with Return are captured before focus leaves
      NewWin   = Val(GetGadgetText(PrefG(1))) : If NewWin < 8 : NewWin = 8 : ElseIf NewWin > 80 : NewWin = 80 : EndIf
      NewScore = Val(GetGadgetText(PrefG(3))) : If NewScore < 40 : NewScore = 40 : ElseIf NewScore > 99 : NewScore = 99 : EndIf
      NewNorm  = Bool(GetGadgetState(PrefG(4)) = #PB_Checkbox_Checked)
      NewDecl  = Bool(GetGadgetState(PrefG(5)) = #PB_Checkbox_Checked)
      NewCross = Bool(GetGadgetState(PrefG(6)) = #PB_Checkbox_Checked)
      NewStand = Bool(GetGadgetState(PrefG(7)) = #PB_Checkbox_Checked)
      NewGain  = Bool(GetGadgetState(PrefG(8)) = #PB_Checkbox_Checked)
      NewSem   = Bool(GetGadgetState(PrefG(9)) = #PB_Checkbox_Checked)
      If NewWin <> *Cfg\MinWindow Or NewScore <> *Cfg\MinScorePct Or
         NewNorm <> *Cfg\NormalizeLit Or NewDecl <> *Cfg\SkipVarDecls Or
         NewCross <> *Cfg\IgnoreCrossExternal Or NewStand <> *Cfg\SkipStandaloneFiles Or
         NewGain <> *Cfg\FilterByGain Or NewSem <> *Cfg\IncludeSemantic
        *Cfg\MinWindow           = NewWin
        *Cfg\MinScorePct         = NewScore
        *Cfg\NormalizeLit        = NewNorm
        *Cfg\SkipVarDecls        = NewDecl
        *Cfg\IgnoreCrossExternal = NewCross
        *Cfg\SkipStandaloneFiles = NewStand
        *Cfg\FilterByGain        = NewGain
        *Cfg\IncludeSemantic     = NewSem
        RD_SyncPrefs(*Cfg, #True)
        Changed = #True
      EndIf
    EndIf
    ClearKeyboardBuffer(Win)
    CloseWindow(Win)
  EndIf
  DisableWindow(ParentWin, #False)
  EnablePBBWindow()
  SetActiveWindow(ParentWin)
  ProcedureReturn Changed
EndProcedure
;
Procedure RD_ApplyTheme()
  ;
  ; Role: Re-applies the active PBBrowser color theme and custom 7pt zone header fonts
  ;       to the open Redundancy window.
  ;
  If RD_GD\Window >= 0 And IsWindow(RD_GD\Window)
    ApplyDarkModeToWindow(RD_GD\Window)
    PBBTH_ApplyDialogTheme(RD_GD\Window, @RD_GD\LblStatus, @RD_GD\BtnLocB, RD_GD\LblZoneA, RD_GD\LblZoneB)
    ; Override bold 9pt PBBTitleFont with 7pt regular font so filename + line range fit cleanly on 2 lines
    SetGadgetFont(RD_GD\LblZoneA, PBBProgressLegendFont)
    SetGadgetFont(RD_GD\LblZoneB, PBBProgressLegendFont)
  EndIf
EndProcedure
;
Procedure RD_SetGadgetsTitles(RefreshData.b = #False)
  ;
  ; Role: Updates the RedundancyTool window title and all localized gadget captions and column headers.
  ;
  If RD_GD\Window < 0 Or Not IsWindow(RD_GD\Window) : ProcedureReturn : EndIf
  SetWindowTitle(RD_GD\Window, GetTextFromCatalogPB("RedundancyToolTitle"))
  SetGadgetText(RD_GD\BtnPrefs, GetTextFromCatalogPB("Preferences") + "...")
  SetGadgetItemText(RD_GD\LstMatches, -1, GetTextFromCatalogPB("RD_ColScore"), 0)
  SetGadgetItemText(RD_GD\LstMatches, -1, GetTextFromCatalogPB("RD_ColTok"), 1)
  SetGadgetItemText(RD_GD\LstMatches, -1, GetTextFromCatalogPB("RD_ZoneA"), 3)
  SetGadgetItemText(RD_GD\LstMatches, -1, GetTextFromCatalogPB("RD_ZoneB"), 4)
  SetGadgetText(RD_GD\BtnLocA, GetTextFromCatalogPB("RD_LocateIDE"))
  SetGadgetText(RD_GD\BtnCopy, GetTextFromCatalogPB("Copy") + " " + Chr($25BE))
  SetGadgetText(RD_GD\BtnLocB, GetTextFromCatalogPB("RD_LocateIDE"))
  PBBTH_RebuildPopup(@RD_GD\MenuCopy, 201, "RD_CopyPair,RD_CopyList")
  If GetGadgetState(RD_GD\LstMatches) < 0
    SetGadgetText(RD_GD\LblZoneA, GetTextFromCatalogPB("RD_ZoneA"))
    SetGadgetText(RD_GD\LblZoneB, GetTextFromCatalogPB("RD_ZoneB"))
  EndIf
  If RefreshData And ExplorationState = #ExplorationState_Completed
    RD_RunAndPopulate(@RD_GD, @RD_Idx, @RD_Cfg, RD_Matches())
  EndIf
EndProcedure
;
Procedure RD_CloseWindow()
  ;
  ; Role: Restores editor subclassing, persists window geometry, releases match buffers,
  ;       and closes the modeless RedundancyTool window.
  ;
  If RD_GD\Window >= 0 And IsWindow(RD_GD\Window)
    If RD_GD\OldProcA : SetWindowLongPtr_(GadgetID(RD_GD\EdZoneA), #GWL_WNDPROC, RD_GD\OldProcA) : EndIf
    If RD_GD\OldProcB : SetWindowLongPtr_(GadgetID(RD_GD\EdZoneB), #GWL_WNDPROC, RD_GD\OldProcB) : EndIf
    UnbindEvent(#PB_Event_SizeWindow, @RD_ResizeGadgets(), RD_GD\Window)
    If GetWindowState(RD_GD\Window) = #PB_Window_Normal
      RecordWindowDimInPref(PBBrowserPrefile$, RD_GD\Window, "_RD_Window")
    EndIf
    CloseWindow(RD_GD\Window)
  EndIf
  If RD_GD\MenuCopy >= 0 And IsMenu(RD_GD\MenuCopy) : FreeMenu(RD_GD\MenuCopy) : EndIf
  RD_GD\Window = #PB_Ignore : RD_GD\MenuCopy = #PB_Ignore : RD_GD\OldProcA = 0 : RD_GD\OldProcB = 0 : RD_NeedRefresh = #False
  ClearList(RD_Matches())
  ClearStructure(@RD_Idx, RD_Index) : InitializeStructure(@RD_Idx, RD_Index)
EndProcedure
;
Procedure RD_RefreshIfNeeded()
  ;
  ; Role: Re-analyzes and repopulates the modeless Redundancy window once project files finish updating.
  ;
  If RD_NeedRefresh = #False Or ExplorationState <> #ExplorationState_Completed : ProcedureReturn : EndIf
  RD_NeedRefresh = #False
  If RD_GD\Window >= 0 And IsWindow(RD_GD\Window)
    RD_RunAndPopulate(@RD_GD, @RD_Idx, @RD_Cfg, RD_Matches())
  EndIf
EndProcedure
;
Procedure.i RD_HandleEvent(EventID)
  ;
  ; Role: Processes events belonging to the modeless RedundancyTool window forwarded from PBBrowserMainProc.
  ; Output: Returns #True when EventID targeted the RedundancyTool window and was consumed.
  ;
  Protected Quit.b, SelIdx, Pair$
  ;
  If RD_GD\Window < 0 Or Not IsWindow(RD_GD\Window) Or EventWindow() <> RD_GD\Window : ProcedureReturn #False : EndIf
  Select EventID
    Case #PB_Event_CloseWindow
      Quit = #True
    Case #PB_Event_Menu
      Select EventMenu()
        Case 101 : Quit = #True
        Case 201
          SelIdx = GetGadgetState(RD_GD\LstMatches)
          If SelIdx >= 0 And SelectElement(RD_Matches(), SelIdx)
            Pair$ = GetGadgetItemText(RD_GD\LstMatches, SelIdx, 0) + " | " + GetGadgetItemText(RD_GD\LstMatches, SelIdx, 1) + " tok | " + GetGadgetItemText(RD_GD\LstMatches, SelIdx, 2) + #CRLF$ + #CRLF$ +
                    "--- " + GetTextFromCatalogPB("RD_ZoneA") + " [" + GetFilePart(RD_Idx\Blocks(RD_Matches()\BlockA)\FileName) + " L." + Str(RD_Matches()\LineA1) + ".." + Str(RD_Matches()\LineA2) + "] " + RD_Idx\Blocks(RD_Matches()\BlockA)\DisplayName + " ---" + #CRLF$ +
                    RD_ExtractLineRange(RD_Idx\Blocks(RD_Matches()\BlockA)\FileName, RD_Matches()\StartPosA, RD_Matches()\EndPosA) + #CRLF$ + #CRLF$ +
                    "--- " + GetTextFromCatalogPB("RD_ZoneB") + " [" + GetFilePart(RD_Idx\Blocks(RD_Matches()\BlockB)\FileName) + " L." + Str(RD_Matches()\LineB1) + ".." + Str(RD_Matches()\LineB2) + "] " + RD_Idx\Blocks(RD_Matches()\BlockB)\DisplayName + " ---" + #CRLF$ +
                    RD_ExtractLineRange(RD_Idx\Blocks(RD_Matches()\BlockB)\FileName, RD_Matches()\StartPosB, RD_Matches()\EndPosB)
            SetClipboardText(Pair$)
          EndIf
        Case 202 : SetClipboardText(RD_FormatMatchesReport(@RD_Idx, @RD_Cfg, RD_Matches()))
      EndSelect
    Case #PB_Event_Gadget
      Select EventGadget()
        Case RD_GD\BtnPrefs
          If RD_EditPreferences(RD_GD\Window, @RD_Cfg)
            RD_RunAndPopulate(@RD_GD, @RD_Idx, @RD_Cfg, RD_Matches())
          EndIf
        Case RD_GD\BtnCopy
          If RD_GD\MenuCopy >= 0 And IsMenu(RD_GD\MenuCopy)
            DisableMenuItem(RD_GD\MenuCopy, 201, Bool(GetGadgetState(RD_GD\LstMatches) < 0))
            PBBTH_ShowGadgetPopup(RD_GD\MenuCopy, RD_GD\Window, RD_GD\BtnCopy)
          EndIf
        Case RD_GD\BtnLocA, RD_GD\BtnLocB
          SelIdx = GetGadgetState(RD_GD\LstMatches)
          If SelIdx >= 0 And SelectElement(RD_Matches(), SelIdx)
            If EventGadget() = RD_GD\BtnLocA
              OpenFileWithPureBasicIDE(GetFilePart(RD_Idx\Blocks(RD_Matches()\BlockA)\FileName), Str(RD_Matches()\LineA1))
            Else
              OpenFileWithPureBasicIDE(GetFilePart(RD_Idx\Blocks(RD_Matches()\BlockB)\FileName), Str(RD_Matches()\LineB1))
            EndIf
          EndIf
        Case RD_GD\LstMatches
          SelIdx = GetGadgetState(RD_GD\LstMatches)
          If SelIdx >= 0 And SelectElement(RD_Matches(), SelIdx)
            SetGadgetText(RD_GD\LblZoneA, GetTextFromCatalogPB("RD_ZoneA") + " [" + GetFilePart(RD_Idx\Blocks(RD_Matches()\BlockA)\FileName) + " L." + Str(RD_Matches()\LineA1) + ".." + Str(RD_Matches()\LineA2) + "]" +
                          #LF$ + RD_Idx\Blocks(RD_Matches()\BlockA)\DisplayName)
            SetGadgetText(RD_GD\LblZoneB, GetTextFromCatalogPB("RD_ZoneB") + " [" + GetFilePart(RD_Idx\Blocks(RD_Matches()\BlockB)\FileName) + " L." + Str(RD_Matches()\LineB1) + ".." + Str(RD_Matches()\LineB2) + "]" +
                          #LF$ + RD_Idx\Blocks(RD_Matches()\BlockB)\DisplayName)
            SetGadgetText(RD_GD\EdZoneA, RD_ExtractLineRange(RD_Idx\Blocks(RD_Matches()\BlockA)\FileName, RD_Matches()\StartPosA, RD_Matches()\EndPosA))
            SetGadgetText(RD_GD\EdZoneB, RD_ExtractLineRange(RD_Idx\Blocks(RD_Matches()\BlockB)\FileName, RD_Matches()\StartPosB, RD_Matches()\EndPosB))
            DisableGadget(RD_GD\BtnLocA, #False)
            DisableGadget(RD_GD\BtnLocB, #False)
          EndIf
      EndSelect
  EndSelect
  If Quit : RD_CloseWindow() : EndIf
  ProcedureReturn #True
EndProcedure
;
Procedure RedundancyDetectorTool()
  ;
  ; Role: Opens (or brings to front) the modeless Code Redundancy Detector tool window.
  ;
  Protected WWidth = 820, WHeight = 580, M = 14, WinFlags
  ;
  If RD_GD\Window >= 0 And IsWindow(RD_GD\Window)
    If GetWindowState(RD_GD\Window) = #PB_Window_Minimize : SetWindowState(RD_GD\Window, #PB_Window_Normal) : EndIf
    SetActiveWindow(RD_GD\Window)
    ProcedureReturn #True
  EndIf
  If PBBTH_EnsureProjectReady() = #False : ProcedureReturn #False : EndIf
  ;
  ClearStructure(@RD_GD, RD_Gadgets) : RD_GD\Window = #PB_Ignore : RD_GD\MenuCopy = #PB_Ignore : RD_NeedRefresh = #False
  RD_SyncPrefs(@RD_Cfg, #False)
  WinFlags = #PB_Window_Invisible | #PB_Window_SystemMenu | #PB_Window_SizeGadget | #PB_Window_MinimizeGadget | #PB_Window_MaximizeGadget
  RD_GD\Window = OpenWindowFromPrefCoordonnates(PBBrowserPrefile$, GetTextFromCatalogPB("RedundancyToolTitle"), WWidth, WHeight, WinFlags, "_RD_Window", WindowID(GPBBGadgets\PBBWindow))
  If RD_GD\Window
    WindowBounds(RD_GD\Window, 450, 420, #PB_Ignore, #PB_Ignore)
    StickyWindow(RD_GD\Window, GetGadgetState(GPBBGadgets\BStick))
    ;
    RD_GD\LblStatus  = TextGadget(#PB_Any, M, 12, 100, 20, "")
    RD_GD\BtnPrefs   = ButtonGadget(#PB_Any, WWidth - M - 124, 8, 124, 26, "")
    RD_GD\LstMatches = ListIconGadget(#PB_Any, M, 42, WWidth - M * 2, 200, "", 56,
                                      #PB_ListIcon_FullRowSelect | #PB_ListIcon_AlwaysShowSelection | #PB_ListIcon_GridLines)
    AddGadgetColumn(RD_GD\LstMatches, 1, "", 44)
    AddGadgetColumn(RD_GD\LstMatches, 2, "Gain", 64)
    AddGadgetColumn(RD_GD\LstMatches, 3, "", 240)
    AddGadgetColumn(RD_GD\LstMatches, 4, "", 240)
    ;
    RD_GD\LblZoneA = TextGadget(#PB_Any, M, 250, 100, 30, "")
    RD_GD\LblZoneB = TextGadget(#PB_Any, M, 250, 100, 30, "")
    RD_GD\EdZoneA  = EditorGadget(#PB_Any, M, 282, 100, 100, #PB_Editor_ReadOnly | #PB_Editor_WordWrap)
    RD_GD\EdZoneB  = EditorGadget(#PB_Any, M, 282, 100, 100, #PB_Editor_ReadOnly | #PB_Editor_WordWrap)
    RD_GD\BtnLocA  = ButtonGadget(#PB_Any, M, WHeight - 38, 132, 26, "")
    RD_GD\BtnCopy  = ButtonGadget(#PB_Any, 0, WHeight - 38, 124, 26, "")
    RD_GD\BtnLocB  = ButtonGadget(#PB_Any, WWidth - M - 132, WHeight - 38, 132, 26, "")
    ;
    RD_SetGadgetsTitles() : RD_ApplyTheme()
    RD_ResizeGadgets()
    RD_GD\OldProcA = SetWindowLongPtr_(GadgetID(RD_GD\EdZoneA), #GWL_WNDPROC, @RD_SyncScrollCallback())
    RD_GD\OldProcB = SetWindowLongPtr_(GadgetID(RD_GD\EdZoneB), #GWL_WNDPROC, @RD_SyncScrollCallback())
    BindEvent(#PB_Event_SizeWindow, @RD_ResizeGadgets(), RD_GD\Window)
    AddKeyboardShortcut(RD_GD\Window, #PB_Shortcut_Escape, 101)
    HideWindow(RD_GD\Window, #False)
    RD_RunAndPopulate(@RD_GD, @RD_Idx, @RD_Cfg, RD_Matches())
  Else
    RD_GD\Window = #PB_Ignore
  EndIf
  ProcedureReturn #True
EndProcedure
;
RegisterCustomTool("InCatalog:RedundancyToolTitle", "InCatalog:RedundancyToolEx", @RedundancyDetectorTool(), 0)
; IDE Options = PureBasic 6.41 (Windows - x64)
; EnableXP
; DPIAware
; UseMainFile = ..\..\PBBrowser.pb
; IDE Options = PureBasic 6.40 (Windows - x64)
; CursorPosition = 942
; FirstLine = 938
; Folding = ------
; EnableXP
; DPIAware
; UseMainFile = ..\..\PBBrowser.pb