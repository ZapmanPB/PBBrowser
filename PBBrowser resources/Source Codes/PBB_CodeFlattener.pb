; *******************************************************************************
;
;                           PBBrowser_FlattenTool.pb
;
;         Standalone Single-File .pb Exporter & Unused-Code Pruner Tool
;
; *******************************************************************************
;
; ===============================================================================
; 1. FLATTEN EXPORTER CONSTANTS & STRUCTURES
; ===============================================================================
;
EnumerationBinary FT_OptionFlags
  #FT_AddFileBanners  = 1   ; Insert '; === File.pb ===' banners when switching files (unless EraseComments is set).
  #FT_PruneDeadZones  = 2   ; Strip inactive CompilerIf / CompilerSelect intervals recorded in DeadZones().
  #FT_PruneUnused     = 4   ; Strip unused top-level elements (\Used = #False) and their orphan 'Declare' headers.
  #FT_EraseComments   = 8   ; Strip all code comments via DeleteCommentsAndSpacesFromPBCode().
  #FT_CleanSpaces     = 16  ; Strip indentation, extra spaces, and blank lines via DeleteCommentsAndSpacesFromPBCode().
  #FT_RewriteBinPaths = 32  ; Rewrite IncludeBinary and UseIcon paths relative to the exported .pb file directory.
  #FT_OutClipboard    = 64  ; Copy the generated standalone .pb code to the Windows clipboard.
  #FT_OutSaveFile     = 128 ; Write the generated standalone .pb code to disk.
  #FT_OutOpenInIDE    = 256 ; Open the saved .pb file directly in the PureBasic IDE via PureBasicProgAddr$.
EndEnumeration
;
Structure FT_ConfigStruct
  Flags.i
  OutputFile.s
EndStructure
;
Structure FT_GadgetsStruct
  Window.i
  ;
  ; Contiguous gadget IDs ordered for pointer-based font and theme styling:
  LblSecContent.i
  ChkFileBanners.i
  ChkPruneDeadZones.i
  ChkPruneUnused.i
  ChkEraseComments.i
  ChkCleanSpaces.i
  ChkRewriteBinPaths.i
  ;
  Out.PBBTH_OutputGadgets
  ;
  BtnCancel.i
  BtnOK.i
EndStructure
;
; ===============================================================================
; 2. DEFAULT PATH & OPTIONS DIALOG MANAGEMENT
; ===============================================================================
;- Default path and options dialog helpers
;{
Procedure.s FT_BuildDefaultOutputFile()
  ;
  ; Role: Computes the default output path ('<ProjectOrMain>_Standalone.pb') next to the active project or main file.
  ;
  Protected BaseFile$ = PBBCurrentProject$
  ;
  If BaseFile$ = ""
    BaseFile$ = PBBFicPrincipalPB$
  EndIf
  If BaseFile$ = ""
    ProcedureReturn ""
  EndIf
  ProcedureReturn GetPathPart(BaseFile$) + FilePartSsExt(BaseFile$) + "_Standalone.pb"
EndProcedure
;
Procedure.i FT_UpdateWindowState(*GD.FT_GadgetsStruct)
  ;
  ; Role: Synchronizes dependent checkboxes (disabling file banners when all comments are erased,
  ;       and toggling file-output controls) and returns #True when validation is allowed.
  ;
  Protected CanValidate
  ;
  DisableGadget(*GD\ChkFileBanners, Bool(GetGadgetState(*GD\ChkEraseComments) = #PB_Checkbox_Checked))
  ; Path rewriting requires a target output directory; keep enabled whenever StrOutFile holds a path:
  DisableGadget(*GD\ChkRewriteBinPaths, Bool(Trim(GetGadgetText(*GD\Out\StrOutFile)) = ""))
  CanValidate = PBBTH_UpdateOutputControls(@*GD\Out, *GD\BtnOK, #True)
  ;
  ProcedureReturn CanValidate
EndProcedure
;
Procedure.i FlattenToolOptionsWindow(*Config.FT_ConfigStruct)
  ;
  ; Role: Displays the themed modal configuration dialog for the Standalone Single-File Exporter,
  ;       persisting option flags in PBBrowser preferences via _FT_Flags.
  ; Output: Populates '*Config' and returns #True if validated, or #False if cancelled.
  ;
  Protected GD.FT_GadgetsStruct
  Protected WWidth = 540, WHeight = 410, Margins = 18, LineHeight = 22, ButtonHeight = 28
  Protected YPos, InnerX = Margins + 8, FullInnerW = WWidth - Margins * 2 - 8
  Protected Ev, CanValidate, Validated, DefFlags, SavedFlags
  ;
  DefFlags = #FT_AddFileBanners | #FT_PruneDeadZones | #FT_RewriteBinPaths | #FT_OutSaveFile
  If FileSize(PureBasicProgAddr$) >= 2 : DefFlags | #FT_OutOpenInIDE : EndIf
  SavedFlags = PBBTH_PrefLong("_FT_Flags", DefFlags)
  If (SavedFlags & (#FT_OutClipboard | #FT_OutSaveFile)) = 0 : SavedFlags | #FT_OutSaveFile : EndIf
  ;
  GD\Window = PBBTH_OpenModalDialog(WWidth, WHeight, GetTextFromCatalogPB("FlattenToolTitle"))
  If GD\Window
    ; --- Section 1: Code Content and Cleanup ---
    YPos                   = 14
    GD\LblSecContent       = TextGadget(#PB_Any, Margins, YPos, WWidth - Margins * 2, 20, GetTextFromCatalogPB("FT_SecContent"))
    YPos + 24
    GD\ChkFileBanners      = CheckBoxGadget(#PB_Any, InnerX, YPos, FullInnerW, LineHeight, GetTextFromCatalogPB("FT_AddFileBanners"))
    SetGadgetState(GD\ChkFileBanners, Bool(SavedFlags & #FT_AddFileBanners))
    YPos + 26
    GD\ChkPruneDeadZones   = CheckBoxGadget(#PB_Any, InnerX, YPos, FullInnerW, LineHeight, GetTextFromCatalogPB("FT_PruneDeadZones"))
    SetGadgetState(GD\ChkPruneDeadZones, Bool(SavedFlags & #FT_PruneDeadZones))
    YPos + 26
    GD\ChkPruneUnused      = CheckBoxGadget(#PB_Any, InnerX, YPos, FullInnerW, LineHeight, GetTextFromCatalogPB("FT_PruneUnused"))
    SetGadgetState(GD\ChkPruneUnused, Bool(SavedFlags & #FT_PruneUnused))
    YPos + 26
    GD\ChkEraseComments    = CheckBoxGadget(#PB_Any, InnerX, YPos, FullInnerW, LineHeight, GetTextFromCatalogPB("FT_EraseComments"))
    SetGadgetState(GD\ChkEraseComments, Bool(SavedFlags & #FT_EraseComments))
    YPos + 26
    GD\ChkCleanSpaces      = CheckBoxGadget(#PB_Any, InnerX, YPos, FullInnerW, LineHeight, GetTextFromCatalogPB("FT_CleanSpaces"))
    SetGadgetState(GD\ChkCleanSpaces, Bool(SavedFlags & #FT_CleanSpaces))
    YPos + 26
    GD\ChkRewriteBinPaths  = CheckBoxGadget(#PB_Any, InnerX, YPos, FullInnerW, LineHeight, GetTextFromCatalogPB("FT_RewriteBinPaths"))
    SetGadgetState(GD\ChkRewriteBinPaths, Bool(SavedFlags & #FT_RewriteBinPaths))
    ;
    ; --- Section 2: Output Destination ---
    YPos = PBBTH_CreateOutputSection(@GD\Out, Margins, WWidth, YPos, "FT_SecOutput", "FT_OpenInIDE",
                                     FT_BuildDefaultOutputFile(), Bool(SavedFlags & #FT_OutClipboard), Bool(SavedFlags & #FT_OutSaveFile),
                                     Bool((SavedFlags & #FT_OutOpenInIDE) And FileSize(PureBasicProgAddr$) >= 2), LineHeight)
    ;
    ; --- Bottom Action Buttons ---
    YPos         = WHeight - ButtonHeight - 14
    GD\BtnCancel = ButtonGadget(#PB_Any, WWidth - Margins - 210, YPos, 100, ButtonHeight, GetTextFromCatalogPB("Cancel"))
    GD\BtnOK     = ButtonGadget(#PB_Any, WWidth - Margins - 100, YPos, 100, ButtonHeight, GetTextFromCatalogPB("OK"), #PB_Button_Default)
    ;
    PBBTH_ApplyDialogTheme(GD\Window, @GD\LblSecContent, @GD\BtnOK, GD\LblSecContent, GD\Out\LblSecOutput)
    CanValidate = FT_UpdateWindowState(@GD)
    PBBTH_ShowModalDialog(GD\Window)
    ;
    Repeat
      Ev = PBBTH_PollModalDialog(GD\Window, GD\BtnOK, GD\BtnCancel, CanValidate)
      If Ev = -1 Or Ev = -2 : Validated = Bool(Ev = -2) : Break : EndIf
      If Ev = GD\Out\BtnBrowse : PBBTH_BrowseOutputFile(GD\Out\StrOutFile, "FlattenToolTitle", "FT_FileFilter") : EndIf
      CanValidate = FT_UpdateWindowState(@GD)
    ForEver
    If Validated
      ClearStructure(*Config, FT_ConfigStruct)
      *Config\OutputFile = Trim(GetGadgetText(GD\Out\StrOutFile))
      If GetGadgetState(GD\ChkFileBanners) = #PB_Checkbox_Checked And GetGadgetState(GD\ChkEraseComments) = #PB_Checkbox_Unchecked
        *Config\Flags | #FT_AddFileBanners
      EndIf
      If GetGadgetState(GD\ChkPruneDeadZones) = #PB_Checkbox_Checked  : *Config\Flags | #FT_PruneDeadZones  : EndIf
      If GetGadgetState(GD\ChkPruneUnused) = #PB_Checkbox_Checked     : *Config\Flags | #FT_PruneUnused     : EndIf
      If GetGadgetState(GD\ChkEraseComments) = #PB_Checkbox_Checked   : *Config\Flags | #FT_EraseComments   : EndIf
      If GetGadgetState(GD\ChkCleanSpaces) = #PB_Checkbox_Checked     : *Config\Flags | #FT_CleanSpaces     : EndIf
      If GetGadgetState(GD\ChkRewriteBinPaths) = #PB_Checkbox_Checked And *Config\OutputFile <> "" : *Config\Flags | #FT_RewriteBinPaths : EndIf
      If GetGadgetState(GD\Out\ChkClipboard) = #PB_Checkbox_Checked   : *Config\Flags | #FT_OutClipboard    : EndIf
      If GetGadgetState(GD\Out\ChkSaveFile) = #PB_Checkbox_Checked
        *Config\Flags | #FT_OutSaveFile
        If GetGadgetState(GD\Out\ChkOpen) = #PB_Checkbox_Checked : *Config\Flags | #FT_OutOpenInIDE : EndIf
      EndIf
      SavedFlags = *Config\Flags
      If GetGadgetState(GD\ChkFileBanners) = #PB_Checkbox_Checked : SavedFlags | #FT_AddFileBanners : EndIf
      If GetGadgetState(GD\Out\ChkOpen) = #PB_Checkbox_Checked    : SavedFlags | #FT_OutOpenInIDE   : EndIf
      PBBTH_PrefLong("_FT_Flags", SavedFlags, #True)
    EndIf
    PBBTH_CloseModalDialog(GD\Window)
  EndIf
  ProcedureReturn Validated
EndProcedure
;}
;
; ===============================================================================
; 3. SKIP-INTERVAL COLLECTION & SINGLE-PASS SEGMENT REWRITER
; ===============================================================================
;- Skip-interval builder and segment stream rewriter
;{
Procedure FT_AddExpandedSkipRange(*Buf.String, IDELimitPos, StartPos, EndPos, List RawRanges.PBBTH_IntRange())
  ;
  ; Role: Expands [StartPos, EndPos] to clean statement boundaries while preserving required ':' or #CR
  ;       separators between any surviving statements on the left and right of the skipped span.
  ;
  Protected *Base, *LeftScan.Character, *RightScan.Character, *Limit.Character
  Protected AtLineStart, AtLineEnd
  ;
  If *Buf = 0 Or StartPos < 1 Or EndPos < StartPos Or StartPos > IDELimitPos
    ProcedureReturn
  EndIf
  If EndPos > IDELimitPos : EndPos = IDELimitPos : EndIf
  ;
  *Base  = @*Buf\s
  *Limit = PosToChar(*Base, IDELimitPos) + SizeOf(Character)
  ;
  ; 1. Inspect left context (line start vs ':' after an upstream statement on the same line):
  *LeftScan = PosToChar(*Base, StartPos) - SizeOf(Character)
  SkipSpacesBackward(*LeftScan, *Base)
  If *LeftScan < *Base : AtLineStart = #True : Else : AtLineStart = Bool(*LeftScan\c = #CR) : EndIf
  ;
  ; 2. Inspect right context (EOL vs downstream statement on the same line):
  *RightScan = PosToChar(*Base, EndPos) + SizeOf(Character)
  SkipSpaces(*RightScan)
  If *RightScan < *Limit And *RightScan\c = ';'
    GoToEOL_AndExtractComment(@*RightScan)
  EndIf
  AtLineEnd = Bool(*RightScan >= *Limit Or *RightScan\c = #CR Or *RightScan\c = 0)
  ;
  ; 3. Adjust StartPos and EndPos so surviving neighbors remain separated by ':' or #CR:
  If AtLineStart
    StartPos = ComputeLenFromChars(*Base, *LeftScan) + 2
    If AtLineEnd
      ; Standalone line(s): consume trailing comment and the terminating #CR
      EndPos = ComputeLenFromChars(*Base, *RightScan) + Bool(*RightScan < *Limit And *RightScan\c = #CR)
    ElseIf *RightScan\c = ':' And PeekC(*RightScan + SizeOf(Character)) <> ':'
      ; Span starts a multi-statement line ('Span : StmtB'): consume trailing ':' and spaces
      GoNextChar(*RightScan)
      SkipSpaces(*RightScan)
      EndPos = ComputeLenFromChars(*Base, *RightScan)
    Else
      ; Multi-line DeadZone ending before an indented directive: preserve the directive's leading spaces
      *RightScan = PosToChar(*Base, EndPos)
      SkipSpacesBackward(*RightScan, PosToChar(*Base, StartPos))
      If *RightScan\c = #CR : EndPos = ComputeLenFromChars(*Base, *RightScan) + 1 : EndIf
    EndIf
  ElseIf AtLineEnd
    ; Trailing span after ':' ('StmtA : Span'): strip preceding ':' + spaces, but keep the line's #CR
    If *LeftScan\c = ':' And (*LeftScan = *Base Or PeekC(*LeftScan - SizeOf(Character)) <> ':')
      *LeftScan - SizeOf(Character)
      SkipSpacesBackward(*LeftScan, *Base)
      StartPos = ComputeLenFromChars(*Base, *LeftScan) + 2
    EndIf
    EndPos = ComputeLenFromChars(*Base, *RightScan)
  Else
    ; Middle span ('StmtA : Span : StmtB' or 'CompilerIf 0 : Dead : CompilerEndIf'):
    ; keep the left ':' intact (plus one space if present) and consume any trailing ':' + spaces
    If PeekC(PosToChar(*Base, StartPos)) = #Space : StartPos + 1 : EndIf
    If *RightScan\c = ':' And PeekC(*RightScan + SizeOf(Character)) <> ':'
      GoNextChar(*RightScan)
      SkipSpaces(*RightScan)
    EndIf
    EndPos = ComputeLenFromChars(*Base, *RightScan)
  EndIf
  ;
  If EndPos >= StartPos
    AddElement(RawRanges())
    RawRanges()\StartPos = StartPos
    RawRanges()\EndPos   = EndPos
  EndIf
EndProcedure
;
Procedure.i FT_CanPruneTopLevelVarDecl(Decl$, FileName$, ModuleID)
  ;
  ; Role: Verifies that a top-level variable declaration ('Global', 'Threaded', or 'Define')
  ;       is not a 'ReDim' and that every sibling variable on a comma-separated declaration line
  ;       is also unused before allowing the statement to be stripped.
  ;
  Protected *Char.Character
  Protected Args$, Item$, LHS$, Tok$
  Protected Idx, HasPar, VarID, CanPrune = #True
  ;
  If Left(LCase(Trim(Decl$)), 5) = "redim"
    ProcedureReturn #False
  EndIf
  Args$ = ParseArguments(Decl$)
  If FindString(Args$, #TAB$) = 0
    ProcedureReturn #True
  EndIf
  ;
  PushListPosition(ElementList())
  Repeat
    Idx + 1
    Item$ = Trim(StringField(Args$, Idx, #TAB$))
    If Item$ = "" : Break : EndIf
    LHS$   = Trim(StringField(Item$, 1, "="))
    HasPar = Bool(FindString(LHS$, "(") > 0)
    LHS$   = Trim(StringField(LHS$, 1, "("))
    *Char  = @LHS$
    Repeat
      SkipSpaces(*Char)
      Tok$ = ExtractOrSkipNextToken(@LHS$, @*Char)
      ExtractOptionalDotType(@LHS$, @*Char)
    Until Tok$ = "" Or FindString(",global,threaded,define,newlist,newmap,dim,redim,", "," + LCase(Tok$) + ",") = 0
    If Tok$ = ""
      CanPrune = #False
      Break
    EndIf
    VarID = FindElementInList(LCase(Tok$), #PBBVariable, 0, FileName$, -1, HasPar, "", 0, ModuleID)
    If VarID = 0 Or ElementList()\Used
      CanPrune = #False
      Break
    EndIf
  ForEver
  PopListPosition(ElementList())
  ;
  ProcedureReturn CanPrune
EndProcedure
;
Procedure FT_BuildFileSkipRanges(FileName$, Flags, List MergedRanges.PBBTH_IntRange())
  ;
  ; Role: Builds a flat, sorted, non-overlapping list of 1-based character intervals to omit
  ;       from 'FileName$' (combining inactive DeadZones() and unused AST elements + orphan Declares).
  ;
  Protected *Buf.String = GetPointedCodeFromFile(FileName$, #False)
  Protected *SavedElem
  Protected IDELimitPos, ElemType, ModID, CanPruneElem
  Protected NewList RawRanges.PBBTH_IntRange()
  Protected NewList CEDList.CED_Structure()
  ;
  ClearList(MergedRanges())
  If *Buf = 0 Or *Buf\s = ""
    ProcedureReturn
  EndIf
  IDELimitPos = FindIDENotations(*Buf) - 1
  If IDELimitPos < 1
    ProcedureReturn
  EndIf
  ;
  ; 1. Collect inactive CompilerIf / CompilerSelect zones when requested:
  If (Flags & #FT_PruneDeadZones) And IsFileInMemory(FileName$)
    ForEach PBB_FileListing()\DeadZones()
      FT_AddExpandedSkipRange(*Buf, IDELimitPos, PBB_FileListing()\DeadZones()\StartingPos,
                              PBB_FileListing()\DeadZones()\EndingPos, RawRanges())
    Next
  EndIf
  ;
  ; 2. Collect unused top-level elements and any secondary 'Declare' / 'Module' / top-level 'Define' blocks:
  If Flags & #FT_PruneUnused
    *SavedElem = @ElementList()
    ForEach ElementList()
      If ElementList()\Used = #False And ElementList()\StartingPos > 0
        ElemType     = ElementList()\Type
        ModID        = ElementList()\EnclosingModuleID
        CanPruneElem = #False
        Select ElemType
          Case #PBBProcedure, #PBBMacro, #PBBStructure, #PBBInterface, #PBBEnumeration, #PBBModule, #PBBImport
            CanPruneElem = #True
          Case #PBBLabel
            CanPruneElem = Bool(ModID <= 0)
          Case #PBBConstant
            ; Only prune standalone constants outside Enumerations
            CanPruneElem = Bool(ElementList()\LocalVarContainer <= 0 And ElementList()\Continued = "")
          Case #PBBVariable
            CanPruneElem = Bool(ElementList()\VariableSpecie = "Global" Or ElementList()\VariableSpecie = "Threaded" Or
                                ElementList()\VariableSpecie = "Define" Or ElementList()\VariableSpecie = "Shared")
        EndSelect
        ;
        If CanPruneElem
          If ElementList()\FileName = FileName$ And
             (ElemType <> #PBBVariable Or
              (ElementList()\LocalVarContainer <= 0 And FT_CanPruneTopLevelVarDecl(ElementList()\Declaration, FileName$, ModID)))
            FT_AddExpandedSkipRange(*Buf, IDELimitPos, ElementList()\StartingPos, ElementList()\EndingPos, RawRanges())
          EndIf
          If ElementList()\Continued <> "" And
             (ElemType = #PBBProcedure Or ElemType = #PBBEnumeration Or ElemType = #PBBModule Or
              ElemType = #PBBImport Or ElemType = #PBBVariable)
            CED_StringToList(ElementList()\Continued, CEDList())
            ForEach CEDList()
              If CEDList()\Filename = FileName$ And
                 (ElemType <> #PBBVariable Or
                  (CEDList()\DirectContainer <= 0 And FT_CanPruneTopLevelVarDecl(CEDList()\Declaration, FileName$, ModID)))
                FT_AddExpandedSkipRange(*Buf, IDELimitPos, CEDList()\StartingPos, CEDList()\EndingPos, RawRanges())
              EndIf
            Next
          EndIf
        EndIf
      EndIf
    Next
    If *SavedElem
      ChangeCurrentElement(ElementList(), *SavedElem)
    EndIf
  EndIf
  ;
  ; 3. Sort and coalesce overlapping or adjacent intervals for O(1) streaming jumps:
  PBBTH_MergeIntRanges(RawRanges(), MergedRanges(), #True)
EndProcedure
;
Procedure.s FT_ProcessSegment(FileName$, StartPos, EndPos, Flags, OutRefFile$, Map ActiveIncludePaths.s(), List SkipRanges.PBBTH_IntRange())
  ;
  ; Role: Streams slice [StartPos, EndPos] of 'FileName$' in a single pointer pass:
  ;       - Jumps over merged SkipRanges() (DeadZones and unused elements) in O(1),
  ;       - Strips IncludeFile, XIncludeFile, and IncludePath statements while tracking ActiveIncludePaths(),
  ;       - Rewrites IncludeBinary literal/constant paths relative to 'OutRefFile$' when #FT_RewriteBinPaths is set,
  ;       - Evaluates #PB_Compiler_IsMainFile / #PB_Compiler_IsIncludeFile inside included files so guard semantics hold.
  ;
  Protected *Buf.String = GetPointedCodeFromFile(FileName$, #False)
  Protected *StringStartingAdr, *Char.Character, *Limit.Character, *CopyStart.Character, *StmtStart.Character, *TokStart.Character
  Protected IDELimitPos, CurPos, MacroDepth, HasSkipRange, IsStartOfStmt, IsIncludedFile, FirstLow
  Protected TokLCase$, RawExpr$, EvalVal$, FullBinPath$, RewrittenBinPath$, CurIncPath$, OutChunk$
  ;
  If *Buf = 0 Or *Buf\s = "" Or StartPos < 1 Or EndPos < StartPos
    ProcedureReturn ""
  EndIf
  ;
  IDELimitPos = FindIDENotations(*Buf) - 1
  If EndPos > IDELimitPos
    EndPos = IDELimitPos
  EndIf
  If StartPos > EndPos
    ProcedureReturn ""
  EndIf
  ;
  IsIncludedFile = Bool(LCase(FileName$) <> LCase(PBBFicPrincipalPB$))
  If FindMapElement(ActiveIncludePaths(), LCase(FileName$))
    CurIncPath$ = ActiveIncludePaths()
  EndIf
  ;
  HasSkipRange = Bool(FirstElement(SkipRanges()) <> 0)
  While HasSkipRange And SkipRanges()\EndPos < StartPos
    HasSkipRange = Bool(NextElement(SkipRanges()) <> 0)
  Wend
  ;
  *StringStartingAdr = @*Buf\s
  *Char              = PosToChar(*StringStartingAdr, StartPos)
  *Limit             = PosToChar(*StringStartingAdr, EndPos) + SizeOf(Character)
  *CopyStart         = *Char
  IsStartOfStmt      = #True
  ;
  While *Char < *Limit And *Char\c <> 0
    CurPos = CharToPos(*Char)
    While HasSkipRange And SkipRanges()\EndPos < CurPos
      HasSkipRange = Bool(NextElement(SkipRanges()) <> 0)
    Wend
    If HasSkipRange And CurPos >= SkipRanges()\StartPos
      If *Char > *CopyStart
        OutChunk$ + PeekS(*CopyStart, ComputeLenFromChars(*CopyStart, *Char))
      EndIf
      *Char = PosToChar(*StringStartingAdr, SkipRanges()\EndPos) + SizeOf(Character)
      If *Char > *Limit : *Char = *Limit : EndIf
      *CopyStart    = *Char
      IsStartOfStmt = #True
      HasSkipRange  = Bool(NextElement(SkipRanges()) <> 0)
      Continue
    EndIf
    ;
    If *Char\c = #Space Or *Char\c = #NonBreakableSpace
      SkipSpaces(*Char)
      Continue
    ElseIf *Char\c = #CR
      GoNextChar(*Char)
      IsStartOfStmt = #True
      Continue
    ElseIf *Char\c = ':'
      If IsModuleUsage(@*Char)
        IsStartOfStmt = #False
      Else
        GoNextChar(*Char)
        IsStartOfStmt = #True
      EndIf
      Continue
    ElseIf *Char\c = ';'
      GoToEOL_AndExtractComment(@*Char)
      Continue
    ElseIf IsStringOrCharLiteralStart(*Char)
      ExtractOrSkipNextString(@*Char, *Char\c, #True)
      IsStartOfStmt = #False
      Continue
    EndIf
    ;
    FirstLow = *Char\c | 32
    If IsStartOfStmt And (FirstLow = 'm' Or FirstLow = 'e' Or FirstLow = 'i' Or FirstLow = 'x')
      *StmtStart = *Char
      If *StmtStart > *CopyStart
        While *StmtStart > *CopyStart And
              (PeekC(*StmtStart - SizeOf(Character)) = #Space Or PeekC(*StmtStart - SizeOf(Character)) = #NonBreakableSpace)
          *StmtStart - SizeOf(Character)
        Wend
        If *StmtStart > *CopyStart And PeekC(*StmtStart - SizeOf(Character)) <> #CR
          *StmtStart = *Char
        EndIf
      EndIf
      ;
      TokLCase$     = LCase(ExtractOrSkipNextToken(*StringStartingAdr, @*Char))
      IsStartOfStmt = #False
      If TokLCase$ = "macro"
        MacroDepth + 1
        Continue
      ElseIf TokLCase$ = "endmacro"
        If MacroDepth > 0 : MacroDepth - 1 : EndIf
        Continue
      ElseIf MacroDepth = 0 And (TokLCase$ = "includepath" Or TokLCase$ = "includefile" Or
                                 TokLCase$ = "xincludefile" Or TokLCase$ = "includebinary")
        RawExpr$ = ExtractCompilerDirectiveExpr(*StringStartingAdr, @*Char, #True)
        EvalVal$ = EvalConstExpr(RawExpr$, FileName$, CurPos, -1, #False, #False)
        If Left(EvalVal$, 1) = #DOUBLEQUOTE$
          EvalVal$ = Mid(EvalVal$, 2, Len(EvalVal$) - 2)
        Else
          EvalVal$ = ""
        EndIf
        ;
        If TokLCase$ = "includepath"
          If EvalVal$ <> "" And Right(EvalVal$, 1) <> "\" And Right(EvalVal$, 1) <> "/"
            EvalVal$ + "\"
          EndIf
          CurIncPath$ = EvalVal$
          ActiveIncludePaths(LCase(FileName$)) = CurIncPath$
        EndIf
        ;
        If TokLCase$ = "includebinary"
          If EvalVal$ <> "" And ((Flags & #FT_RewriteBinPaths) Or CurIncPath$ <> "")
            FullBinPath$ = RelativeAddressToFullAddress(CurIncPath$ + EvalVal$, FileName$)
            If (Flags & #FT_RewriteBinPaths) And OutRefFile$ <> ""
              RewrittenBinPath$ = FullAddressToRelativeAddress(FullBinPath$, OutRefFile$)
            Else
              RewrittenBinPath$ = FullBinPath$
            EndIf
            If *Char > *CopyStart
              OutChunk$ + PeekS(*CopyStart, ComputeLenFromChars(*CopyStart, *StmtStart))
            EndIf
            If *StmtStart < *Char And PeekC(*StmtStart) = #Space
              OutChunk$ + PeekS(*StmtStart, ComputeLenFromChars(*StmtStart, PosToChar(*StringStartingAdr, CurPos)))
            EndIf
            OutChunk$ + "IncludeBinary " + #DOUBLEQUOTE$ + RewrittenBinPath$ + #DOUBLEQUOTE$
            *CopyStart = *Char
          EndIf
        Else
          ; Strip IncludePath, IncludeFile, and XIncludeFile statements cleanly (including trailing EOL when standalone):
          If *StmtStart > *CopyStart
            OutChunk$ + PeekS(*CopyStart, ComputeLenFromChars(*CopyStart, *StmtStart))
          EndIf
          SkipSpaces(*Char)
          If *Char < *Limit And *Char\c = ';'
            GoToEOL_AndExtractComment(@*Char)
          EndIf
          If *Char < *Limit And *Char\c = #CR And
             (*StmtStart = *StringStartingAdr Or PeekC(*StmtStart - SizeOf(Character)) = #CR)
            GoNextChar(*Char)
          ElseIf *Char < *Limit And *Char\c = ':' And PeekC(*Char + SizeOf(Character)) <> ':'
            GoNextChar(*Char)
          EndIf
          *CopyStart    = *Char
          IsStartOfStmt = #True
        EndIf
        Continue
      EndIf
      Continue
    EndIf
    ;
    IsStartOfStmt = #False
    If IsIncludedFile And MacroDepth = 0 And *Char\c = '#'
      *TokStart = *Char
      TokLCase$ = LCase(ExtractOrSkipNextToken(*StringStartingAdr, @*Char))
      If TokLCase$ = "#pb_compiler_ismainfile" Or TokLCase$ = "#pb_compiler_isincludefile"
        If *TokStart > *CopyStart
          OutChunk$ + PeekS(*CopyStart, ComputeLenFromChars(*CopyStart, *TokStart))
        EndIf
        OutChunk$ + Str(Bool(TokLCase$ = "#pb_compiler_isincludefile"))
        *CopyStart = *Char
        Continue
      ElseIf *Char > *TokStart
        Continue
      EndIf
    EndIf
    ;
    If IsPBSeparator(*Char\c)
      GoNextChar(*Char)
    Else
      While *Char < *Limit And *Char\c <> 0 And IsPBSeparator(*Char\c) = #False
        GoNextChar(*Char)
      Wend
    EndIf
  Wend
  ;
  If *Char > *CopyStart
    OutChunk$ + PeekS(*CopyStart, ComputeLenFromChars(*CopyStart, *Char))
  EndIf
  ;
  ProcedureReturn Trim(OutChunk$, #CR$)
EndProcedure
;}
;
; ===============================================================================
; 4. COMPILATION SEQUENCE MERGER, IDE FOOTER & ENTRY POINT
; ===============================================================================
;- Main flattening pipeline and tool registration
;{
Structure FT_FileSkipCache
  List Ranges.PBBTH_IntRange()
EndStructure
;
Procedure.s FT_BuildMainFooter(MainFile$, Flags, OutRefFile$)
  ;
  ; Role: Extracts the trailing '; IDE Options' block from 'MainFile$', strips obsolete multi-file
  ;       directives ('UseMainFile', 'Folding', 'CursorPosition', 'FirstLine'), and rewrites
  ;       'UseIcon' / 'AddResource' paths relative to 'OutRefFile$' when #FT_RewriteBinPaths is active.
  ;
  Protected *MainBuf.String = GetPointedCodeFromFile(MainFile$, #False)
  Protected IDEPos, LineIdx, EqPos
  Protected RawFooter$, Line$, KeyLow$, PathVal$, FullPath$, Result$
  ;
  If *MainBuf = 0 Or *MainBuf\s = ""
    ProcedureReturn ""
  EndIf
  IDEPos = FindIDENotations(*MainBuf)
  If IDEPos < 1 Or IDEPos > Len(*MainBuf\s)
    ProcedureReturn ""
  EndIf
  ;
  RawFooter$ = FastMid(*MainBuf\s, IDEPos)
  If FindString(RawFooter$, "; IDE Options = PureBasic") = 0
    ProcedureReturn ""
  EndIf
  ;
  Repeat
    LineIdx + 1
    Line$ = Trim(StringField(RawFooter$, LineIdx, #CR$))
    If Line$ = ""
      If LineIdx > CountString(RawFooter$, #CR$) + 1 : Break : EndIf
      Continue
    EndIf
    KeyLow$ = LCase(Line$)
    If Left(KeyLow$, 16) = "; usemainfile = " Or Left(KeyLow$, 12) = "; folding = " Or
       Left(KeyLow$, 19) = "; cursorposition = " Or Left(KeyLow$, 14) = "; firstline = "
      Continue
    EndIf
    If (Flags & #FT_RewriteBinPaths) And OutRefFile$ <> "" And
       (Left(KeyLow$, 12) = "; useicon = " Or Left(KeyLow$, 16) = "; addresource = ")
      EqPos    = FindString(Line$, "=")
      PathVal$ = Trim(Mid(Line$, EqPos + 1))
      If PathVal$ <> ""
        FullPath$ = RelativeAddressToFullAddress(PathVal$, MainFile$)
        Line$     = Left(Line$, EqPos) + " " + FullAddressToRelativeAddress(FullPath$, OutRefFile$)
      EndIf
    EndIf
    Result$ + Line$ + #CR$
  ForEver
  ;
  ProcedureReturn Trim(Result$, #CR$)
EndProcedure
;
Procedure.s FT_GenerateStandaloneCode(*Config.FT_ConfigStruct, WGadget = 0)
  ;
  ; Role: Traverses PBB_CompilationSequence() in exact compiler order, merges all active code slices,
  ;       applies optional comment/whitespace cleanup via DeleteCommentsAndSpacesFromPBCode(),
  ;       appends the sanitized '; IDE Options' footer, and formats CRLF line endings.
  ;
  Protected *SavedSeq  = @PBB_CompilationSequence()
  Protected *SavedFile = @PBB_FileListing()
  Protected SegFile$, LastEmittedFile$, RelDisplay$, Chunk$, Footer$
  Protected MergedCode.String
  Protected NewMap ActiveIncludePaths.s()
  Protected NewMap CachedSkipRanges.FT_FileSkipCache()
  ;
  If ListSize(PBB_CompilationSequence()) = 0 And PBBFicPrincipalPB$ <> ""
    UpdateVirtualPositionsAndSequence(PBBFicPrincipalPB$, #True)
  EndIf
  ;
  ForEach PBB_CompilationSequence()
    SegFile$ = PBB_CompilationSequence()\FileName$
    If IsFileInMemory(SegFile$) = #False Or PBB_FileListing()\ExcludedByCompilerIf
      Continue
    EndIf
    ;
    If IsGadget(WGadget) And SegFile$ <> LastEmittedFile$
      SetGadgetText(WGadget, GetTextFromCatalogPB("FlattenToolTitle") + #CR$ + GetFilePart(SegFile$))
      UpdateWindow_(GadgetID(WGadget))
    EndIf
    ;
    If FindMapElement(CachedSkipRanges(), LCase(SegFile$)) = 0
      AddMapElement(CachedSkipRanges(), LCase(SegFile$))
      FT_BuildFileSkipRanges(SegFile$, *Config\Flags, CachedSkipRanges()\Ranges())
    EndIf
    ;
    Chunk$ = FT_ProcessSegment(SegFile$, PBB_CompilationSequence()\LocalStartPos,
                               PBB_CompilationSequence()\LocalEndPos, *Config\Flags,
                               *Config\OutputFile, ActiveIncludePaths(), CachedSkipRanges()\Ranges())
    If Chunk$ <> ""
      If MergedCode\s <> ""
        MergedCode\s + #CR$ + ";" + #CR$
      EndIf
      If (*Config\Flags & #FT_AddFileBanners) And SegFile$ <> LastEmittedFile$
        RelDisplay$ = FullAddressToRelativeAddress(SegFile$, PBBFicPrincipalPB$)
        MergedCode\s + "; ===========================================================================" + #CR$ +
                       "; " + RelDisplay$ + #CR$ +
                       "; ===========================================================================" + #CR$
      EndIf
      MergedCode\s + Chunk$
      LastEmittedFile$ = SegFile$
    EndIf
  Next
  ;
  If *SavedSeq  : ChangeCurrentElement(PBB_CompilationSequence(), *SavedSeq) : Else : ResetList(PBB_CompilationSequence()) : EndIf
  If *SavedFile : ChangeCurrentElement(PBB_FileListing(), *SavedFile)        : Else : ResetList(PBB_FileListing())        : EndIf
  ;
  If MergedCode\s = ""
    ProcedureReturn ""
  EndIf
  ;
  ; Apply optional comment stripping and/or whitespace compaction before appending the IDE Options footer:
  If *Config\Flags & (#FT_EraseComments | #FT_CleanSpaces)
    DeleteCommentsAndSpacesFromPBCode(@MergedCode, Bool((*Config\Flags & #FT_CleanSpaces) <> 0),
                                      Bool((*Config\Flags & #FT_EraseComments) <> 0))
    MergedCode\s = Trim(MergedCode\s, #CR$)
  EndIf
  ;
  Footer$ = FT_BuildMainFooter(PBBFicPrincipalPB$, *Config\Flags, *Config\OutputFile)
  If Footer$ <> ""
    MergedCode\s + #CR$ + #CR$ + Footer$
  EndIf
  MergedCode\s + #CR$
  ApplyLineEnding(@MergedCode, #LineEnding_CRLF)
  ;
  ProcedureReturn MergedCode\s
EndProcedure
;
Procedure FlattenProjectTool()
  ;
  ; Role: Entry point for the Standalone Single-File Exporter custom tool.
  ;       Completes any pending AST exploration, prompts for export options, generates the
  ;       flattened .pb source, and dispatches it to the clipboard, disk, and/or PureBasic IDE.
  ;
  Protected Config.FT_ConfigStruct
  Protected WGadget, Output$
  ;
  If PBBTH_EnsureProjectReady() = #False
    ProcedureReturn #False
  EndIf
  ;
  If FlattenToolOptionsWindow(@Config) = #False
    ProcedureReturn #False
  EndIf
  ;
  ; Guard against overwriting the active main source file itself:
  If (Config\Flags & #FT_OutSaveFile) And LCase(Config\OutputFile) = LCase(PBBFicPrincipalPB$)
    AlertInPBBWindow(GetTextFromCatalogPB("ErrorWithFile") + " " + Config\OutputFile)
    ProcedureReturn #False
  EndIf
  ;
  DisablePBBWindow()
  WGadget = OpenWaitWindow(GPBBGadgets\PBBWindow, GetTextFromCatalogPB("FlattenToolTitle"))
  Output$ = FT_GenerateStandaloneCode(@Config, WGadget)
  If IsGadget(WGadget)
    DestroyParentWindow(WGadget)
  EndIf
  EnablePBBWindow()
  ;
  ProcedureReturn PBBTH_DispatchToolOutput(Output$, GetTextFromCatalogPB("FlattenToolTitle"),
                                           Bool(Config\Flags & #FT_OutClipboard),
                                           Bool(Config\Flags & #FT_OutSaveFile),
                                           Config\OutputFile,
                                           Bool(Config\Flags & #FT_OutOpenInIDE))
EndProcedure
;
RegisterCustomTool("InCatalog:FlattenToolTitle", "InCatalog:FlattenToolEx", @FlattenProjectTool(), 0)
;}
; IDE Options = PureBasic 6.40 (Windows - x64)
; CursorPosition = 567
; FirstLine = 459
; Folding = z--
; EnableXP
; DPIAware
; UseMainFile = ..\..\PBBrowser.pb