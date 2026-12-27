; ****************************************************************************
;
;                              PBB_IPCQuery.pb
;             Silent Duplex AST Query Handler for PBBrowser
;
; Receives '@@PB_IPC_QUERY' requests over Pipe.pbi from PBPatch, ensures the
; requested project and AST exploration state are ready without stealing focus,
; queries ElementList(), ST_GenerateSignatures(), and ListVariables(), and
; returns structured per-command results back over the pipe.
;
; ****************************************************************************
;
Structure IPC_SubReq
  ID$
  Cmd$
  Arg$
  FileRaw$
  Occ.i
  MinScore.i
  MaxResults.i
EndStructure
;
Structure IPC_Hit
  FixedID.i
  StartPos.i
  EndPos.i
  FilePath$
  ElemName$
  PureName$
  ModName$
  UsageChildren$
  UsageParents$
EndStructure
;
Procedure.i IPC_MatchFile(CandidateFile$, FileSpec$)
  ;
  ; Role: Returns #True when 'CandidateFile$' matches 'FileSpec$' (empty/all matches all files;
  ;       otherwise matches by exact path, project-relative path, or bare filename).
  ;
  Protected Raw$ = LCase(Trim(ReplaceString(FileSpec$, "/", "\")))
  Protected Rel$
  ;
  If Raw$ = "" Or Raw$ = "all" Or Raw$ = "*" : ProcedureReturn #True : EndIf
  If Left(Raw$, 2) = ".\" : Raw$ = Mid(Raw$, 3) : EndIf
  Rel$ = LCase(ReplaceString(ST_GetDisplayFilePath(CandidateFile$), "/", "\"))
  ProcedureReturn Bool(LCase(CandidateFile$) = Raw$ Or Rel$ = Raw$ Or (FindString(Raw$, "\") = 0 And LCase(GetFilePart(CandidateFile$)) = Raw$))
EndProcedure
;
Procedure.i IPC_IsSameProject(ReqProj$)
  ;
  ; Role: Checks whether 'ReqProj$' already matches 'PBBCurrentProject$', 'PBBFicPrincipalPB$',
  ;       or any active source file in 'PBB_FileListing()' to avoid spurious switch prompts.
  ;
  Protected ReqLow$ = LCase(CorrectAddrSyntaxe(ReqProj$))
  ;
  If ReqLow$ = "" : ProcedureReturn #True : EndIf
  If LCase(CorrectAddrSyntaxe(PBBCurrentProject$)) = ReqLow$ Or LCase(CorrectAddrSyntaxe(PBBFicPrincipalPB$)) = ReqLow$
    ProcedureReturn #True
  EndIf
  ForEach PBB_FileListing()
    If PBB_FileListing()\IsActiveInTree And LCase(CorrectAddrSyntaxe(PBB_FileListing()\FileName$)) = ReqLow$
      ProcedureReturn #True
    EndIf
  Next
  ProcedureReturn #False
EndProcedure
;
Procedure.s IPC_FormatTree()
  ;
  ; Role: Builds the inclusion tree from 'PBB_FileListing()' (including CompilerIf exclusion tags,
  ;       DeadZone counts, and binary assets), preserving exact compilation order.
  ;
  Protected NewMap DepthByFile.i()
  Protected Out$, Prefix$, Conn$, Key$, Tag$
  Protected Idx, Total = ListSize(PBB_FileListing()), CurDepth, DeadCnt
  ;
  If Total = 0 : ProcedureReturn "ERROR: No project files are currently loaded in PBBrowser." : EndIf
  Out$ = "=== PBBROWSER PROJECT TREE — " + GetFilePart(PBBFicPrincipalPB$) + " (" + Str(Total) + " source file(s)) ===" + #CRLF$ +
         "Main File : " + PBBFicPrincipalPB$ + #CRLF$
  If PBBCurrentProject$ <> "" : Out$ + "Project   : " + PBBCurrentProject$ + #CRLF$ : EndIf
  Out$ + #CRLF$
  ;
  ForEach PBB_FileListing()
    Idx + 1
    Key$ = LCase(PBB_FileListing()\ParentFileName)
    If PBB_FileListing()\ParentFileName = ""
      CurDepth = 0
      Tag$     = "[MAIN] "
    Else
      If FindMapElement(DepthByFile(), Key$) : CurDepth = DepthByFile() + 1 : Else : CurDepth = 1 : EndIf
      Prefix$ = Space((CurDepth - 1) * 4)
      If Idx = Total : Conn$ = "\--- " : Else : Conn$ = "+--- " : EndIf
      Tag$ = Prefix$ + Conn$
    EndIf
    DepthByFile(LCase(PBB_FileListing()\FileName$)) = CurDepth
    Out$ + Tag$ + ST_GetDisplayFilePath(PBB_FileListing()\FileName$) + " (" + Str(CountString(PBB_FileListing()\FileContentInList\s, #CR$) + 1) + " lines)"
    If PBB_FileListing()\ExcludedByCompilerIf
      Out$ + " [EXCLUDED BY COMPILERIF]"
    Else
      DeadCnt = ListSize(PBB_FileListing()\DeadZones())
      If DeadCnt > 0 : Out$ + " [" + Str(DeadCnt) + " CompilerIf dead zone(s)]" : EndIf
    EndIf
    Out$ + #CRLF$
  Next
  If ListSize(PBB_BinaryFileListing()) > 0
    Out$ + #CRLF$ + "Binary / Included assets (" + Str(ListSize(PBB_BinaryFileListing())) + "):" + #CRLF$
    ForEach PBB_BinaryFileListing()
      Out$ + "  - " + ST_GetDisplayFilePath(PBB_BinaryFileListing()\FileName$) + #CRLF$
    Next
  EndIf
  ProcedureReturn RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
;
Procedure.s IPC_FormatProjectFiles()
  ;
  ; Role: Returns minimal project metadata (optional PROJECT, SUBSYS, FLAGS for CHECKSYNTAX) followed by
  ;       the resolved absolute file list from 'PBB_FileListing()' with 'PBBFicPrincipalPB$' guaranteed first.
  ;
  Protected FileID, Fmt, Pos, DefTarg, TargEnd, q1, q2, i, LineCnt
  Protected Txt$, Targ$, Low$, Line$, SubSys$, Flags$, ExeFmt$, Out$, MainLow$
  ;
  If ListSize(PBB_FileListing()) = 0 : ProcedureReturn "ERROR: No project files are currently loaded in PBBrowser." : EndIf
  If PBBCurrentProject$ <> "" And FileSize(PBBCurrentProject$) > 0
    FileID = ReadFile(#PB_Any, PBBCurrentProject$, #PB_File_SharedRead | #PB_File_SharedWrite)
    If FileID
      Fmt  = ReadStringFormat(FileID)
      Txt$ = ReadString(FileID, Fmt | #PB_File_IgnoreEOL)
      CloseFile(FileID)
      Repeat
        Pos = FindString(Txt$, "<target ", Pos + 1, #PB_String_NoCase)
        If Pos = 0 : Break : EndIf
        If DefTarg = 0 : DefTarg = Pos : EndIf
        If FindString(Mid(Txt$, Pos, FindString(Txt$, ">", Pos) - Pos + 1), "default=" + #DOUBLEQUOTE$ + "1" + #DOUBLEQUOTE$, 1, #PB_String_NoCase)
          DefTarg = Pos : Break
        EndIf
      ForEver
      If DefTarg
        TargEnd = FindString(Txt$, "</target>", DefTarg, #PB_String_NoCase)
        If TargEnd > DefTarg
          Targ$ = Mid(Txt$, DefTarg, TargEnd - DefTarg)
          Pos   = FindString(Targ$, "<subsystem ", 1, #PB_String_NoCase)
          If Pos
            q1 = FindString(Targ$, "value=" + #DOUBLEQUOTE$, Pos, #PB_String_NoCase)
            If q1 : q1 + 7 : q2 = FindString(Targ$, #DOUBLEQUOTE$, q1) : If q2 > q1 : SubSys$ = Mid(Targ$, q1, q2 - q1) : EndIf : EndIf
          EndIf
          Pos = FindString(Targ$, "<options ", 1, #PB_String_NoCase)
          If Pos
            Line$ = Mid(Targ$, Pos, FindString(Targ$, ">", Pos) - Pos + 1)
            If FindString(Line$, "thread=" + #DOUBLEQUOTE$ + "1" + #DOUBLEQUOTE$, 1, #PB_String_NoCase)  : Flags$ + " THREAD"  : EndIf
            If FindString(Line$, "onerror=" + #DOUBLEQUOTE$ + "1" + #DOUBLEQUOTE$, 1, #PB_String_NoCase) : Flags$ + " ONERROR" : EndIf
          EndIf
          Pos = FindString(Targ$, "<format ", 1, #PB_String_NoCase)
          If Pos
            q1 = FindString(Targ$, "exe=" + #DOUBLEQUOTE$, Pos, #PB_String_NoCase)
            If q1 : q1 + 5 : q2 = FindString(Targ$, #DOUBLEQUOTE$, q1) : If q2 > q1 : ExeFmt$ = LCase(Trim(Mid(Targ$, q1, q2 - q1))) : EndIf : EndIf
          EndIf
        EndIf
      EndIf
    EndIf
  ElseIf PBBFicPrincipalPB$ <> "" And FileSize(PBBFicPrincipalPB$) > 0
    FileID = ReadFile(#PB_Any, PBBFicPrincipalPB$, #PB_File_SharedRead | #PB_File_SharedWrite)
    If FileID
      Fmt  = ReadStringFormat(FileID)
      Txt$ = ReadString(FileID, Fmt | #PB_File_IgnoreEOL)
      CloseFile(FileID)
      Pos  = FindString(Txt$, "; IDE Options =")
      If Pos
        Txt$    = ReplaceString(ReplaceString(Mid(Txt$, Pos), #CRLF$, #CR$), #LF$, #CR$)
        LineCnt = CountString(Txt$, #CR$) + 1
        For i = 1 To LineCnt
          Line$ = Trim(StringField(Txt$, i, #CR$))
          If Left(Line$, 1) <> ";" : Continue : EndIf
          Line$ = Trim(Mid(Line$, 2)) : Low$ = LCase(Line$)
          If Left(Low$, 12) = "subsystem = "            : SubSys$ = Trim(Mid(Line$, 13))
          ElseIf Left(Low$, 19) = "executableformat = " : ExeFmt$ = LCase(Trim(Mid(Line$, 20)))
          ElseIf Low$ = "enablethread"                  : Flags$ + " THREAD"
          ElseIf Low$ = "enableonerror"                 : Flags$ + " ONERROR"
          EndIf
        Next
      EndIf
    EndIf
  EndIf
  If ExeFmt$ = "console"                                : Flags$ + " CONSOLE"
  ElseIf ExeFmt$ = "dll" Or Left(ExeFmt$, 6) = "shared" : Flags$ + " DLL"
  EndIf
  Flags$ = Trim(Flags$)
  If PBBCurrentProject$ <> "" : Out$ + "PROJECT: " + PBBCurrentProject$ + #CRLF$ : EndIf
  If SubSys$ <> ""            : Out$ + "SUBSYS: " + SubSys$ + #CRLF$             : EndIf
  If Flags$ <> ""             : Out$ + "FLAGS: " + Flags$ + #CRLF$               : EndIf
  If PBBFicPrincipalPB$ <> ""
    Out$ + PBBFicPrincipalPB$ + #CRLF$
    MainLow$ = LCase(PBBFicPrincipalPB$)
  EndIf
  ForEach PBB_FileListing()
    If LCase(PBB_FileListing()\FileName$) <> MainLow$
      Out$ + PBB_FileListing()\FileName$ + #CRLF$
    EndIf
  Next
  ProcedureReturn RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
;
Procedure.s IPC_FormatSignatures(ScopeFile$)
  ;
  ; Role: Generates procedure signatures (with Role comments, call graph, and global/shared annotations)
  ;       via ST_GenerateSignatures(), supplemented by indexed #PBBMacro declarations.
  ;
  Protected Cfg.ST_ConfigStruct
  Protected *Saved = @ElementList()
  Protected Res$, MacroOut$, ModName$, LineNo
  ;
  If ScopeFile$ <> "" And LCase(ScopeFile$) <> "all" And ScopeFile$ <> "*"
    ForEach PBB_FileListing()
      If IPC_MatchFile(PBB_FileListing()\FileName$, ScopeFile$)
        Cfg\ScopeFile = PBB_FileListing()\FileName$
        Break
      EndIf
    Next
    If Cfg\ScopeFile = "" : ProcedureReturn "ERROR: File '" + ScopeFile$ + "' was not found in active project." : EndIf
  EndIf
  Cfg\Flags = #ST_KeepProcKeyword | #ST_KeepHeaderComments
  If ExplorationState = #ExplorationState_Completed
    Cfg\Flags | #ST_AnnotateCallGraph | #ST_AnnotateGlobals
  EndIf
  Res$ = Trim(ReplaceString(ST_GenerateSignatures(@Cfg, 0), #CRLF$, #CR$), #CR$)
  Res$ = ReplaceString(Res$, #CR$, #CRLF$)
  ;
  ; Append #PBBMacro declarations matching ScopeFile$ (since ST_GenerateSignatures targets #PBBProcedure):
  ForEach ElementList()
    If ElementList()\Type = #PBBMacro And ElementList()\StartingPos > 0 And IPC_MatchFile(ElementList()\FileName, ScopeFile$)
      LineNo   = GetNoLineFromFilenameAndPos(ElementList()\FileName, ElementList()\StartingPos)
      ModName$ = GetEnclosingModuleName(ElementList()\EnclosingModuleID)
      MacroOut$ + "  [" + ST_GetDisplayFilePath(ElementList()\FileName) + ":L." + Str(LineNo)
      If ModName$ <> "" : MacroOut$ + " | Module " + ModName$ : EndIf
      MacroOut$ + "] " + Trim(ElementList()\Declaration) + #CRLF$
    EndIf
  Next
  If *Saved : ChangeCurrentElement(ElementList(), *Saved) : EndIf
  If MacroOut$ <> ""
    If Res$ <> "" : Res$ + #CRLF$ + #CRLF$ : EndIf
    Res$ + "=== MACROS ===" + #CRLF$ + RTrim(RTrim(MacroOut$, #LF$), #CR$)
  EndIf
  If Res$ = "" : ProcedureReturn "=== SIGNATURES — None found ===" : EndIf
  ProcedureReturn Res$
EndProcedure
;
Structure IPC_DeclEntry
  StartPos.i
  LineNo.i
  IsField.i
  Decl$
  LineTxt$
EndStructure
;
Procedure.s IPC_FormatDeclares(ScopeFile$)
  ;
  ; Role: Extracts Structures (with their #PBBField members sorted by source position), Interfaces,
  ;       Enumerations, Constants (without redundant '= X' literal suffixes), Modules, and deduplicated
  ;       top-level Global/Threaded/Dim/NewList/NewMap declarations.
  ;
  Protected *Saved = @ElementList()
  Protected NewList Entries.IPC_DeclEntry()
  Protected Out$, FileHdr$, ModName$, UnusedTag$, ValTag$, Decl$, PrevDecl$
  Protected LineNo, PrevLine, EqPos, MatchedFile
  ;
  ForEach PBB_FileListing()
    If IPC_MatchFile(PBB_FileListing()\FileName$, ScopeFile$) = #False : Continue : EndIf
    MatchedFile = #True
    FileHdr$    = ""
    ClearList(Entries())
    ForEach ElementList()
      If ElementList()\FileName <> PBB_FileListing()\FileName$ Or ElementList()\StartingPos <= 0 : Continue : EndIf
      If ElementList()\Type = #PBBStructure Or ElementList()\Type = #PBBEnumeration Or
         ElementList()\Type = #PBBInterface Or ElementList()\Type = #PBBConstant Or
         ElementList()\Type = #PBBModule Or ElementList()\Type = #PBBField Or
         (ElementList()\Type = #PBBVariable And ElementList()\LocalVarContainer <= 0)
        LineNo     = GetNoLineFromStrAndPos(@PBB_FileListing()\FileContentInList, ElementList()\StartingPos)
        ModName$   = GetEnclosingModuleName(ElementList()\EnclosingModuleID)
        Decl$      = Trim(ElementList()\Declaration)
        UnusedTag$ = ""
        If ExplorationState = #ExplorationState_Completed And ElementList()\Used = #False And ElementList()\Type <> #PBBField
          UnusedTag$ = " [Unused]"
        EndIf
        ValTag$ = ""
        If ElementList()\Type = #PBBConstant And ElementList()\Value <> "" And ElementList()\Value <> "UnResolved"
          EqPos = FindString(Decl$, "=")
          If EqPos = 0 Or Trim(Mid(Decl$, EqPos + 1)) <> ElementList()\Value
            ValTag$ = " = " + ElementList()\Value
          EndIf
        EndIf
        AddElement(Entries())
        Entries()\StartPos = ElementList()\StartingPos
        Entries()\LineNo   = LineNo
        Entries()\IsField  = Bool(ElementList()\Type = #PBBField)
        Entries()\Decl$    = Decl$
        If Entries()\IsField
          Entries()\LineTxt$ = "      ." + ElementList()\Name
        Else
          Entries()\LineTxt$ = "  [L." + Str(LineNo)
          If ModName$ <> "" : Entries()\LineTxt$ + " | " + ModName$ : EndIf
          Entries()\LineTxt$ + "] " + Decl$ + ValTag$ + UnusedTag$
        EndIf
      EndIf
    Next
    SortStructuredList(Entries(), #PB_Sort_Ascending, OffsetOf(IPC_DeclEntry\StartPos), TypeOf(IPC_DeclEntry\StartPos))
    PrevLine = -1 : PrevDecl$ = ""
    ForEach Entries()
      If Entries()\IsField = #False
        If Entries()\LineNo = PrevLine And Entries()\Decl$ = PrevDecl$ : Continue : EndIf
        PrevLine  = Entries()\LineNo
        PrevDecl$ = Entries()\Decl$
      EndIf
      FileHdr$ + Entries()\LineTxt$ + #CRLF$
    Next
    If FileHdr$ <> ""
      If Out$ <> "" : Out$ + #CRLF$ + #CRLF$ : EndIf
      Out$ + "=== DECLARES: " + ST_GetDisplayFilePath(PBB_FileListing()\FileName$) + " ===" + #CRLF$ + RTrim(RTrim(FileHdr$, #LF$), #CR$)
    EndIf
  Next
  If *Saved : ChangeCurrentElement(ElementList(), *Saved) : EndIf
  If MatchedFile = #False : ProcedureReturn "ERROR: File '" + ScopeFile$ + "' was not found in active project." : EndIf
  If Out$ = "" : ProcedureReturn "=== DECLARES — None found ===" : EndIf
  ProcedureReturn Out$
EndProcedure
;
Procedure.i IPC_ResolveElement(Spec$, ScopeFile$, Occ, *Hit.IPC_Hit, *OutHits.Integer = 0)
  ;
  ; Role: Locates a matching element in 'ElementList()' by optional container kind, optional 'Mod::' prefix,
  ;       and purified identifier name, populating '*Hit' (and optional total match count '*OutHits')
  ;       without disturbing 'ElementList()' cursor.
  ;
  Protected *Saved = @ElementList()
  Protected Raw$ = Trim(Spec$), Low$, KindLow$, ReqModLow$, NameLow$
  Protected TargetType, SpacePos, ColonPos, Hits
  ;
  ClearStructure(*Hit, IPC_Hit)
  Low$ = LCase(Raw$)
  If Left(Low$, 7) = "before " Or Left(Low$, 6) = "after "
    SpacePos = FindString(Raw$, " ")
    Raw$     = Trim(Mid(Raw$, SpacePos + 1))
  EndIf
  SpacePos = FindString(Raw$, " ")
  If SpacePos > 0
    KindLow$ = RTrim(LCase(StringField(Left(Raw$, SpacePos - 1), 1, ".")), "$")
    Select KindLow$
      Case "procedure", "procedurec", "proceduredll", "procedurecdll" : TargetType = #PBBProcedure
      Case "macro"                                                    : TargetType = #PBBMacro
      Case "structure"                                                : TargetType = #PBBStructure
      Case "enumeration", "enumerationbinary"                         : TargetType = #PBBEnumeration
      Case "interface"                                                : TargetType = #PBBInterface
      Case "module", "declaremodule"                                  : TargetType = #PBBModule
      Case "constant"                                                 : TargetType = #PBBConstant
      Case "variable", "global"                                       : TargetType = #PBBVariable
      Case "field"                                                    : TargetType = #PBBField
    EndSelect
    If TargetType > 0 : Raw$ = Trim(Mid(Raw$, SpacePos + 1)) : EndIf
  EndIf
  ColonPos = FindString(Raw$, "::")
  If ColonPos > 1
    ReqModLow$ = LCase(Trim(Left(Raw$, ColonPos - 1)))
    Raw$       = Trim(Mid(Raw$, ColonPos + 2))
  EndIf
  NameLow$ = PurifyElementName(Raw$)
  If NameLow$ = "" : ProcedureReturn #False : EndIf
  ;
  ForEach ElementList()
    If ElementList()\StartingPos <= 0 Or ElementList()\EndingPos < ElementList()\StartingPos : Continue : EndIf
    If TargetType > 0 And ElementList()\Type <> TargetType : Continue : EndIf
    If ScopeFile$ <> "" And IPC_MatchFile(ElementList()\FileName, ScopeFile$) = #False : Continue : EndIf
    If ReqModLow$ <> "" And LCase(GetEnclosingModuleName(ElementList()\EnclosingModuleID)) <> ReqModLow$ : Continue : EndIf
    If ElementList()\PurifiedName = NameLow$
      Hits + 1
      If Occ <= 0 Or Hits = Occ
        *Hit\FixedID        = ElementList()\FixedID
        *Hit\StartPos       = ElementList()\StartingPos
        *Hit\EndPos         = ElementList()\EndingPos
        *Hit\FilePath$      = ElementList()\FileName
        *Hit\ElemName$      = ElementList()\Name
        *Hit\PureName$      = ElementList()\PurifiedName
        *Hit\ModName$       = GetEnclosingModuleName(ElementList()\EnclosingModuleID)
        *Hit\UsageChildren$ = ElementList()\UsageChildren
        *Hit\UsageParents$  = ElementList()\UsageParents
        If Occ > 0 : Break : EndIf
      EndIf
    EndIf
  Next
  If *OutHits : *OutHits\i = Hits : EndIf
  If *Saved : ChangeCurrentElement(ElementList(), *Saved) : EndIf
  ProcedureReturn Bool(*Hit\FixedID > 0)
EndProcedure
;
Procedure.s IPC_FormatCalleesOrCallers(Mode$, Spec$, ScopeFile$, Occ)
  ;
  ; Role: Reports either called elements (\UsageChildren when Mode$ = "CALLEES") or calling elements
  ;       (\UsageParents when Mode$ = "CALLERS") for 'Spec$' in O(1) via ElementFixedIndexes().
  ;
  Protected Hit.IPC_Hit
  Protected *Elem.Elements
  Protected IdxList$, Seg$, ModName$, Out$, SegIdx = 1, RefID, LineNo
  ;
  If IPC_ResolveElement(Spec$, ScopeFile$, Occ, @Hit) = #False
    ProcedureReturn "ERROR: Element '" + Spec$ + "' was not found in PBBrowser AST."
  EndIf
  If Mode$ = "CALLEES" : IdxList$ = Hit\UsageChildren$ : Else : IdxList$ = Hit\UsageParents$ : EndIf
  Repeat
    SegIdx + 1
    Seg$ = StringField(IdxList$, SegIdx, "/")
    If Seg$ = "" : Break : EndIf
    RefID = Val(Seg$)
    If RefID = -1 And Mode$ = "CALLERS"
      Out$ + "  - Out-of-procedure / main scope" + #CRLF$
    ElseIf RefID > 0 And RefID < NextElementID
      *Elem = ElementFixedIndexes(RefID)
      If *Elem And *Elem\StartingPos > 0
        ModName$ = GetEnclosingModuleName(*Elem\EnclosingModuleID)
        LineNo   = GetNoLineFromFilenameAndPos(*Elem\FileName, *Elem\StartingPos)
        Out$ + "  - " + PBBTypeNames$(*Elem\Type) + " "
        If ModName$ <> "" : Out$ + ModName$ + "::" : EndIf
        Out$ + *Elem\Name + "  [" + ST_GetDisplayFilePath(*Elem\FileName) + ":L." + Str(LineNo) + "]" + #CRLF$
      EndIf
    EndIf
  ForEver
  If Out$ = "" : Out$ = "  (None recorded in AST)" + #CRLF$ : EndIf
  ProcedureReturn "=== " + Mode$ + ": " + Hit\ElemName$ + " [" + ST_GetDisplayFilePath(Hit\FilePath$) + "] ===" + #CRLF$ + RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
;
Procedure.s IPC_FormatVars(Spec$, ScopeFile$, Occ)
  ;
  ; Role: Audits parameters, local/global/shared variables, unused/unprotected variables, called procedures,
  ;       and missing identifiers inside a Procedure or Macro via 'ListVariables()'.
  ;
  Protected Hit.IPC_Hit
  Protected VList.VariableListings
  Protected TargetType = #PBBProcedure, RowCnt, r, Row$, Out$
  ;
  If Left(LCase(Trim(Spec$)), 5) = "macro" : TargetType = #PBBMacro : EndIf
  If IPC_ResolveElement(Spec$, ScopeFile$, Occ, @Hit) = #False
    ProcedureReturn "ERROR: Container '" + Spec$ + "' was not found in PBBrowser AST."
  EndIf
  If ListVariables(Hit\PureName$, @VList, TargetType, Hit\ModName$) = #False
    ProcedureReturn "ERROR: ListVariables() could not inspect '" + Hit\ElemName$ + "'."
  EndIf
  Out$ = "=== VARS AUDIT: " + Hit\ElemName$
  If Hit\ModName$ <> "" : Out$ + " (Module " + Hit\ModName$ + ")" : EndIf
  Out$ + " [" + ST_GetDisplayFilePath(Hit\FilePath$) + "] ===" + #CRLF$
  RowCnt = CountString(VList\CompleteList, #CR$)
  For r = 1 To RowCnt
    Row$ = StringField(VList\CompleteList, r, #CR$)
    If Row$ <> ""
      Out$ + "  [" + StringField(Row$, 3, #TAB$) + "] " + LSet(StringField(Row$, 1, #TAB$), 11, " ") + " " + StringField(Row$, 2, #TAB$) + #CRLF$
    EndIf
  Next
  If VList\Unused           <> "" : Out$ + "  * " + VList\Unused + #CRLF$                          : EndIf
  If VList\Unprotected      <> "" : Out$ + "  * " + VList\Unprotected + #CRLF$                     : EndIf
  If VList\CalledProcedures <> "" : Out$ + "  * Called: " + VList\CalledProcedures + #CRLF$        : EndIf
  If VList\MissingElements  <> "" : Out$ + "  * " + VList\MissingElements + #CRLF$                 : EndIf
  ProcedureReturn RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
;
Procedure.s IPC_FormatXRef(Ident$, ScopeFile$)
  ;
  ; Role: Searches active project buffers (skipping comments, string literals, and CompilerIf dead zones)
  ;       for whole-word code occurrences of 'Ident$', reporting relative file, line number, and trimmed line.
  ;
  Protected RawIdent$ = Trim(StringField(Ident$, 1, "(")), LowIdent$, Out$
  Protected PatLen, Pos, PrevC, NextC, HasTrailDollar, HasLeadSigil, LineNo, Hits
  Protected *Buf.String, *LBuf.String, *Base.Character, *LStart.Character, *LEnd.Character
  ;
  If FindString(RawIdent$, "::") : RawIdent$ = StringField(RawIdent$, 2, "::") : EndIf
  LowIdent$ = LCase(Trim(RawIdent$))
  PatLen    = Len(LowIdent$)
  If PatLen = 0 : ProcedureReturn "ERROR: XREF requires a non-empty identifier." : EndIf
  HasTrailDollar = Bool(Right(LowIdent$, 1) = "$")
  HasLeadSigil   = Bool(Left(LowIdent$, 1) = "#" Or Left(LowIdent$, 1) = "*")
  ;
  ForEach PBB_FileListing()
    If PBB_FileListing()\IsActiveInTree = #False Or PBB_FileListing()\ExcludedByCompilerIf Or
       IPC_MatchFile(PBB_FileListing()\FileName$, ScopeFile$) = #False
      Continue
    EndIf
    *Buf  = @PBB_FileListing()\FileContentInList
    *LBuf = @PBB_FileListing()\FileLCaseContentInList
    If *Buf\s = "" Or *LBuf\s = "" : Continue : EndIf
    Pos = 1
    Repeat
      Pos = FindString(*LBuf\s, LowIdent$, Pos)
      If Pos = 0 : Break : EndIf
      PrevC = 0 : NextC = 0
      If Pos > 1 : PrevC = Asc(Mid(*LBuf\s, Pos - 1, 1)) : EndIf
      If Pos + PatLen <= Len(*LBuf\s) : NextC = Asc(Mid(*LBuf\s, Pos + PatLen, 1)) : EndIf
      If ((PrevC >= 'a' And PrevC <= 'z') Or (PrevC >= '0' And PrevC <= '9') Or PrevC = '_' Or (HasLeadSigil = #False And PrevC = '#')) = #False And
         ((NextC >= 'a' And NextC <= 'z') Or (NextC >= '0' And NextC <= '9') Or NextC = '_' Or (HasTrailDollar = #False And NextC = '$')) = #False And
         IsPosInDeadZone(PBB_FileListing()\FileName$, Pos) = #False And
         CheckCodeLineContext(*Buf, Pos, #True, #False) = #CodeCtx_Code
        LineNo  = GetNoLineFromStrAndPos(*Buf, Pos)
        *Base   = @*Buf\s
        *LStart = *Base + (Pos - 1) * SizeOf(Character)
        While *LStart > *Base And PeekC(*LStart - SizeOf(Character)) <> #CR : *LStart - SizeOf(Character) : Wend
        *LEnd = *Base + (Pos - 1) * SizeOf(Character)
        While *LEnd\c And *LEnd\c <> #CR : *LEnd + SizeOf(Character) : Wend
        Hits + 1
        Out$ + "  [" + ST_GetDisplayFilePath(PBB_FileListing()\FileName$) + ":" + Str(LineNo) + "]  " + Trim(PeekS(*LStart, (*LEnd - *LStart) / SizeOf(Character))) + #CRLF$
      EndIf
      Pos + 1
    ForEver
  Next
  If Hits = 0 : ProcedureReturn "=== XREF: '" + RawIdent$ + "' — 0 active code occurrences ===" : EndIf
  ProcedureReturn "=== XREF: '" + RawIdent$ + "' — " + Str(Hits) + " active code occurrence(s) ===" + #CRLF$ + RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
;
Procedure.s IPC_FormatRenameHits(Spec$, ScopeFile$, Occ)
  ;
  ; Role: Resolves a single unambiguous AST element via 'IPC_ResolveElement()', enumerates all
  ;       scope-validated active occurrences via 'FindNextMatchInProject()', and returns read-only
  ;       raw disk coordinates ('RelFile|Line|Col|RawLen') without mutating any project file.
  ;
  Protected *Saved = @ElementList(), *Base.Character, *Ptr.Character
  Protected Hit.IPC_Hit, SD.SearchDetails, FIPS.FIPSPosStruct, RawCode.String
  Protected Hits, Reset = #True, FoundPos, MatchLen, RawStart, RawEnd, LineNo, Col, HitCnt
  Protected LastFile$, RelFile$, Out$
  ;
  If IPC_ResolveElement(Spec$, ScopeFile$, Occ, @Hit, @Hits) = #False
    ProcedureReturn "ERROR: Element '" + Spec$ + "' was not found in PBBrowser AST."
  EndIf
  If Occ <= 0 And Hits > 1
    ProcedureReturn "ERROR: Ambiguous element '" + Spec$ + "' (" + Str(Hits) + " AST matches); specify kind, 'Mod::', 'FILE:', or 'OCC: N'."
  EndIf
  If SelectPBBElement(Hit\FixedID) = #False
    If *Saved : ChangeCurrentElement(ElementList(), *Saved) : EndIf
    ProcedureReturn "ERROR: Element FixedID " + Str(Hit\FixedID) + " is no longer valid."
  EndIf
  FillSearchDetailsFromElement(@ElementList(), @SD)
  If *Saved : ChangeCurrentElement(ElementList(), *Saved) : EndIf
  SD\SearchInCom       = #False
  SD\SearchInQuotes    = #False
  SD\SearchInDeadZones = #False
  ;
  Repeat
    FoundPos = FindNextMatchInProject(@SD, @FIPS, Reset, 0, @MatchLen, 0)
    Reset    = #False
    If FoundPos <= 0 : Break : EndIf
    If FIPS\FileName$ <> LastFile$
      LastFile$ = FIPS\FileName$
      RawCode\s = FileToText(LastFile$, #PB_UTF8, 1)
      RelFile$  = ST_GetDisplayFilePath(LastFile$)
    EndIf
    If RawCode\s <> ""
      RawStart = FilteredPosToRawPos(@RawCode, FoundPos)
      RawEnd   = FilteredPosToRawPos(@RawCode, FoundPos + MatchLen)
      If RawStart > 0 And RawEnd > RawStart
        *Base = @RawCode\s
        *Ptr  = *Base + (RawStart - 1) * SizeOf(Character)
        While *Ptr > *Base And PeekC(*Ptr - SizeOf(Character)) <> #CR And PeekC(*Ptr - SizeOf(Character)) <> #LF
          *Ptr - SizeOf(Character)
        Wend
        Col    = ((RawStart - 1) - ((*Ptr - *Base) / SizeOf(Character))) + 1
        LineNo = GetNoLineFromStrAndPos(FIPS\SearchString, FoundPos)
        Out$ + RelFile$ + "|" + Str(LineNo) + "|" + Str(Col) + "|" + Str(RawEnd - RawStart) + #CRLF$
        HitCnt + 1
      EndIf
    EndIf
  ForEver
  If HitCnt = 0 : ProcedureReturn "ERROR: No active AST occurrences found for '" + Spec$ + "'." : EndIf
  ProcedureReturn RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
;
Procedure.s IPC_FormatRedundancy(FileSpec$, MinScore, MaxRes, Map Overrides.s(), SemanticOnly = #False)
  ;
  ; Role: Runs the redundancy engine in three IPC modes:
  ;       1. SemanticOnly=#True ('@@GET OVERLAP'): pure semantic/wrapper overlap.
  ;       2. Post-patch guard (Overrides() non-empty): lexical + full semantic/wrapper without gain
  ;          filtering, scoped directly to overridden files so legacy code cannot evict new clones.
  ;       3. Standard audit ('@@GET REDUNDANCY'): lexical clones with semantic confidence boost only.
  ;
  Protected Idx.RD_Index
  Protected Cfg.RD_Config
  Protected NewList Matches.RD_Match()
  Protected KeepLimit, KeptCnt, HasOverrides = Bool(MapSize(Overrides()) > 0), KeepMatch
  ;
  If SemanticOnly
    If MinScore <= 0 : MinScore = 70 : EndIf
    If MinScore < 40 : MinScore = 40 : ElseIf MinScore > 100 : MinScore = 100 : EndIf
    If MaxRes <= 0 Or MaxRes > 50 : MaxRes = 30 : EndIf
    Cfg\NormalizeLit    = #False
    Cfg\FilterByGain    = #False
    Cfg\IncludeSemantic = #RD_Sem_Only
    Cfg\MaxResults      = 200
  Else
    If MinScore <= 0 : MinScore = 75 : EndIf
    If MinScore < 50 : MinScore = 50 : ElseIf MinScore > 100 : MinScore = 100 : EndIf
    If HasOverrides
      If MaxRes <= 0 Or MaxRes > 60 : MaxRes = 60 : EndIf
      Cfg\FilterByGain    = #False ; Catch small newly introduced clones regardless of fixed overhead
      Cfg\IncludeSemantic = #RD_Sem_Full
      Cfg\MaxResults      = 200
    Else
      If MaxRes <= 0 Or MaxRes > 30 : MaxRes = 30 : EndIf
      Cfg\FilterByGain    = #True
      Cfg\IncludeSemantic = #RD_Sem_BoostOnly ; Boost lexical matches only (pure Sem belongs to OVERLAP)
      If FileSpec$ <> "" And MaxRes < 200 : Cfg\MaxResults = 200 : Else : Cfg\MaxResults = MaxRes : EndIf
    EndIf
    Cfg\MinWindow       = 20
    Cfg\NormalizeLit    = #True
    Cfg\MaxPerBlockPair = 2
  EndIf
  KeepLimit               = MaxRes
  Cfg\MinScorePct         = MinScore
  Cfg\SkipVarDecls        = #True
  Cfg\IgnoreCrossExternal = #True
  Cfg\SkipStandaloneFiles = #True
  ;
  RD_TokenizeProject(@Idx, @Cfg)
  RD_FindRedundancies(@Idx, @Cfg, Matches())
  ;
  If FileSpec$ <> "" Or SemanticOnly Or HasOverrides
    ForEach Matches()
      KeepMatch = #False
      If HasOverrides
        ForEach Overrides()
          If IPC_MatchFile(Idx\Blocks(Matches()\BlockA)\FileName, MapKey(Overrides())) Or
             IPC_MatchFile(Idx\Blocks(Matches()\BlockB)\FileName, MapKey(Overrides()))
            KeepMatch = #True : Break
          EndIf
        Next
      ElseIf FileSpec$ = "" Or
             IPC_MatchFile(Idx\Blocks(Matches()\BlockA)\FileName, FileSpec$) Or
             IPC_MatchFile(Idx\Blocks(Matches()\BlockB)\FileName, FileSpec$)
        KeepMatch = #True
      EndIf
      If KeepMatch
        KeptCnt + 1
        If KeptCnt > KeepLimit : DeleteElement(Matches()) : EndIf
      Else
        DeleteElement(Matches())
      EndIf
    Next
  EndIf
  ;
  ProcedureReturn RD_FormatMatchesReport(@Idx, @Cfg, Matches())
EndProcedure
;
Structure IPC_DeadNode
  FixedID.l
  Kind$
  DispFile$
  Name$
  LineSpan$
  Lines.i
  IsRoot.b
  ClusterID.i
  Parents$
  Children$
EndStructure
;
Structure IPC_DeadCluster
  ClusterID.i
  TotalLines.i
  ElemCount.i
  FileSummary$
  MultiFile.b
EndStructure
;
Procedure.s IPC_FormatDeadCode(FileSpec$, MaxRes)
  ;
  ; Role: Collects all project-level AST elements marked 'Used = #False' in 'ElementList()'
  ;       (excluding local variables and external '..' libraries unless FileSpec$ = 'all'),
  ;       groups them into connected dead-code clusters via UsageParents/UsageChildren,
  ;       tags root entry points, and sorts clusters by descending total line count.
  ; Parameters:
  ;   FileSpec$ - Optional file filter (empty = project files only, 'all' = include '..' libs).
  ;   MaxRes    - Maximum number of clusters returned (default 50, max 200).
  ; Output: Compact cluster-grouped dead-code report string for '@@GET DEADCODE'.
  ;
  Protected LowFilt$ = LCase(Trim(FileSpec$)), Disp$, Kind$, LineSpan$, Out$, Links$, Tok$, Tag$
  Protected sLine, eLine, SpanL, Limit = MaxRes, NextCID, CurIdx, NbIdx, Pass, TokCnt, k, ShownCnt
  Protected NewList Nodes.IPC_DeadNode()
  Protected NewList Clusters.IPC_DeadCluster()
  Protected NewList Queue.i()
  Protected NewMap DeadMap.i()
  ;
  If Limit <= 0 : Limit = 50 : ElseIf Limit > 200 : Limit = 200 : EndIf
  ForEach ElementList()
    If ElementList()\Used <> #False : Continue : EndIf
    If ElementList()\Type < #PBBProcedure Or ElementList()\Type >= #EndEnumPBBElementTypes : Continue : EndIf
    If ElementList()\Type = #PBBVariable And ElementList()\LocalVarContainer > 0 : Continue : EndIf
    Disp$ = ST_GetDisplayFilePath(ElementList()\FileName)
    If LowFilt$ <> "all" And Left(Disp$, 2) = ".." : Continue : EndIf
    If LowFilt$ <> "" And LowFilt$ <> "all"
      If LCase(Disp$) <> LowFilt$ And LCase(GetFilePart(ElementList()\FileName)) <> LowFilt$
        Continue
      EndIf
    EndIf
    Select ElementList()\Type
      Case #PBBProcedure   : Kind$ = "Procedure"
      Case #PBBMacro       : Kind$ = "Macro"
      Case #PBBStructure   : Kind$ = "Structure"
      Case #PBBInterface   : Kind$ = "Interface"
      Case #PBBEnumeration : Kind$ = "Enumeration"
      Case #PBBModule      : Kind$ = "Module"
      Case #PBBVariable    : Kind$ = ElementList()\VariableSpecie : If Kind$ = "" : Kind$ = "Variable" : EndIf
      Case #PBBConstant    : Kind$ = "Constant"
      Case #PBBLabel       : Kind$ = "Label"
      Case #PBBImport      : Kind$ = "Import"
      Case #PBBImported    : Kind$ = "Imported"
      Default              : Continue
    EndSelect
    sLine = GetNoLineFromFilenameAndPos(ElementList()\FileName, ElementList()\StartingPos)
    eLine = GetNoLineFromFilenameAndPos(ElementList()\FileName, ElementList()\EndingPos)
    If eLine > sLine
      SpanL     = eLine - sLine + 1
      LineSpan$ = "L." + Str(sLine) + ".." + Str(eLine) + " (" + Str(SpanL) + "L)"
    Else
      SpanL     = 1
      LineSpan$ = "L." + Str(sLine)
    EndIf
    AddElement(Nodes())
    Nodes()\FixedID   = ElementList()\FixedID
    Nodes()\Kind$     = Kind$
    Nodes()\DispFile$ = Disp$
    Nodes()\Name$     = ElementList()\Name
    Nodes()\LineSpan$ = LineSpan$
    Nodes()\Lines     = SpanL
    Nodes()\IsRoot    = #True
    Nodes()\Parents$  = ElementList()\UsageParents
    Nodes()\Children$ = ElementList()\UsageChildren
    DeadMap(Str(Nodes()\FixedID)) = ListIndex(Nodes()) + 1
  Next
  If ListSize(Nodes()) = 0
    ProcedureReturn "No unused project elements found."
  EndIf
  ;
  ; Mark non-root nodes (any dead element referenced by another dead element):
  ForEach Nodes()
    If Nodes()\Parents$ <> ""
      TokCnt = CountString(Nodes()\Parents$, "/") + 1
      For k = 1 To TokCnt
        Tok$ = StringField(Nodes()\Parents$, k, "/")
        If Tok$ <> "" And FindMapElement(DeadMap(), Tok$)
          Nodes()\IsRoot = #False
          Break
        EndIf
      Next
    EndIf
  Next
  ;
  ; Build connected components (dead clusters) via undirected BFS over UsageParents + UsageChildren:
  ForEach Nodes()
    If Nodes()\ClusterID > 0 : Continue : EndIf
    NextCID + 1
    Nodes()\ClusterID = NextCID
    AddElement(Clusters())
    Clusters()\ClusterID    = NextCID
    Clusters()\FileSummary$ = Nodes()\DispFile$
    ClearList(Queue())
    AddElement(Queue()) : Queue() = ListIndex(Nodes()) + 1
    While FirstElement(Queue())
      CurIdx = Queue()
      DeleteElement(Queue())
      If SelectElement(Nodes(), CurIdx - 1) = 0 : Continue : EndIf
      Clusters()\TotalLines + Nodes()\Lines
      Clusters()\ElemCount  + 1
      If Clusters()\FileSummary$ <> Nodes()\DispFile$
        Clusters()\MultiFile = #True
      EndIf
      Links$ = Nodes()\Parents$ + "/" + Nodes()\Children$
      TokCnt = CountString(Links$, "/") + 1
      For k = 1 To TokCnt
        Tok$ = StringField(Links$, k, "/")
        If Tok$ <> "" And FindMapElement(DeadMap(), Tok$)
          NbIdx = DeadMap()
          If SelectElement(Nodes(), NbIdx - 1) And Nodes()\ClusterID = 0
            Nodes()\ClusterID = NextCID
            AddElement(Queue()) : Queue() = NbIdx
          EndIf
        EndIf
      Next
    Wend
    If Clusters()\MultiFile : Clusters()\FileSummary$ + " (+other files)" : EndIf
  Next
  ;
  SortStructuredList(Clusters(), #PB_Sort_Descending, OffsetOf(IPC_DeadCluster\TotalLines), TypeOf(IPC_DeadCluster\TotalLines))
  Out$ = "Unused elements: " + Str(ListSize(Nodes())) + " in " + Str(ListSize(Clusters())) + " cluster(s) (sorted by total lines)"
  ForEach Clusters()
    ShownCnt + 1
    If ShownCnt > Limit : Break : EndIf
    Out$ + #CRLF$ + "[Cluster #" + Str(ShownCnt) + " | " + Str(Clusters()\ElemCount) + " elem(s) | " + Str(Clusters()\TotalLines) + "L] " + Clusters()\FileSummary$
    ; List roots first, then dependent dead elements within the cluster:
    For Pass = 1 To 0 Step -1
      ForEach Nodes()
        If Nodes()\ClusterID = Clusters()\ClusterID And Nodes()\IsRoot = Pass
          If Clusters()\ElemCount > 1 And Nodes()\IsRoot : Tag$ = " [root]" : Else : Tag$ = "" : EndIf
          Out$ + #CRLF$ + "  - [" + Nodes()\Kind$ + "] "
          If Clusters()\MultiFile : Out$ + Nodes()\DispFile$ + " : " : EndIf
          Out$ + Nodes()\Name$ + " " + Nodes()\LineSpan$ + Tag$
        EndIf
      Next
    Next
  Next
  If ListSize(Clusters()) > Limit
    Out$ + #CRLF$ + "  ... (" + Str(ListSize(Clusters()) - Limit) + " more cluster(s) omitted; raise '| MAX: N' or narrow with '| FILE: <Name>')"
  EndIf
  ProcedureReturn Out$
EndProcedure
;
Procedure.s IPC_FormatBranches(Arg$, FileSpec$, MaxRes)
  ;
  ; Role: Runs BranchTool's headless 6D topology engine and formats a compact, language-neutral
  ;       summary of hubs, branches, and top reusable helpers ('PROMPT' or filtered on-demand modes).
  ;
  Protected Cfg.BR_Config, Idx.BR_Index
  Protected NewList Branches.BR_Branch()
  Protected NewMap BrName.s(), NewMap BrCat.i(), NewMap SeenDst.b()
  Protected Dim HKeys.q(0)
  Protected *SavedElem, *Buf.String
  Protected LowArg$ = LCase(Trim(Arg$)), FileFilt$, CatTag$, Compact$, Links$, Decl$, Desc$, Out$
  Protected IsPrompt = Bool(LowArg$ = "prompt"), HasFilter, CatHit, NameHit, Matched, IsCommon
  Protected CatID, u, v, eIdx, vLbl, Shown, GrpCnt, HCnt, Limit, i
  Protected Key.q, DegKey.q
  ;
  If LCase(FileSpec$) = "all" Or FileSpec$ = "*"
    Cfg\SkipExternal = #False : Cfg\SkipStandalone = #False
  Else
    Cfg\SkipExternal = #True  : Cfg\SkipStandalone = #True
    FileFilt$        = FileSpec$
  EndIf
  BR_AnalyzeProject(@Idx, @Cfg, Branches())
  If Idx\NodeCount <= 0 : ProcedureReturn "=== BRANCHES — None found ===" : EndIf
  ;
  ForEach Branches()
    BrName(Str(Branches()\BranchID)) = Branches()\Name
    BrCat(Str(Branches()\BranchID))  = Branches()\CatID
  Next
  If ListIndex(ElementList()) >= 0 : *SavedElem = @ElementList() : EndIf
  If IsPrompt : LowArg$ = "" : EndIf
  HasFilter = Bool(LowArg$ <> "" Or FileFilt$ <> "")
  ;
  If IsPrompt
    Out$ = "ARCHITECTURE & CORE HELPERS (BranchTool: " + Str(Idx\NodeCount) + "u"
    If Idx\OrgScorePct >= 0 : Out$ + ", Org=" + Str(Idx\OrgScorePct) + "%" : EndIf
    If Idx\OrphanCount > 0  : Out$ + ", Orphans=" + Str(Idx\OrphanCount) : EndIf
    Out$ + "):" + #CRLF$
  Else
    Out$ = "=== BRANCHES (" + Str(Idx\NodeCount) + "u | Branches=" + Str(Idx\BranchCount) + " | Helpers=" + Str(Idx\HelperCount) + " | Orphans=" + Str(Idx\OrphanCount)
    If Idx\OrgScorePct >= 0 : Out$ + " | Org=" + Str(Idx\OrgScorePct) + "%" : EndIf
    Out$ + ") ===" + #CRLF$
  EndIf
  ;
  ; Single pass over non-helper categories; helpers are emitted ranked by InDeg below
  For CatID = #BR_Cat_Dispatchers To #BR_Cat_Orphans
    If BR_IsHelperRole(CatID) Or (IsPrompt And CatID >= #BR_Cat_OutOfScope) : Continue : EndIf
    CatTag$  = StringField("Dispatchers|Jugglers|Branches|BigIslands|SmallIslands|Init|PrivateHelpers|Helpers|OutOfScope|Orphans", CatID, "|")
    CatHit   = Bool(LowArg$ <> "" And FindString(LCase(CatTag$), LowArg$) > 0)
    Compact$ = ""
    ForEach Branches()
      If Branches()\CatID <> CatID : Continue : EndIf
      If HasFilter
        NameHit = Bool(CatHit Or (LowArg$ <> "" And FindString(LCase(Branches()\Name), LowArg$) > 0))
        Matched = #False
        For u = 0 To Idx\NodeCount - 1
          If Idx\Nodes(u)\Label <> Branches()\BranchID : Continue : EndIf
          If FileFilt$ <> "" And IPC_MatchFile(Idx\Nodes(u)\FileName, FileFilt$) = #False : Continue : EndIf
          If NameHit Or LowArg$ = "" Or FindString(LCase(Idx\Nodes(u)\DisplayName), LowArg$) > 0 : Matched = #True : Break : EndIf
        Next
        If Matched = #False : Continue : EndIf
      EndIf
      Shown + 1
      If IsPrompt And (CatID = #BR_Cat_Islands Or CatID = #BR_Cat_Init)
        If Compact$ <> "" : Compact$ + ", " : EndIf
        Compact$ + Branches()\Name + "(" + Str(Branches()\NodeCount) + "u," + Str(Branches()\TotalLines) + "L)"
        Continue
      EndIf
      Out$ + "- [" + CatTag$ + "] " + Branches()\Name + " (" + Str(Branches()\NodeCount) + "u, " + Str(Branches()\TotalLines) + "L | " + Branches()\FilesList + ")"
      If HasFilter = #False And Branches()\EntryPoints <> "" And (CatID = #BR_Cat_Branches Or CatID = #BR_Cat_BigIslands)
        Out$ + " | Entries: " + Left(Branches()\EntryPoints, 80)
      EndIf
      If CatID = #BR_Cat_Dispatchers Or CatID = #BR_Cat_Jugglers
        ClearMap(SeenDst()) : Links$ = ""
        For u = 0 To Idx\NodeCount - 1
          If Idx\Nodes(u)\Label <> Branches()\BranchID : Continue : EndIf
          eIdx = Idx\Nodes(u)\CallHead
          While eIdx >= 0
            v = Idx\CallEdges(eIdx)\TargetIdx : vLbl = Idx\Nodes(v)\Label
            If vLbl >= 0 And vLbl <> Branches()\BranchID And FindMapElement(BrCat(), Str(vLbl)) And BR_IsHelperRole(BrCat()) = #False And BrCat() <> #BR_Cat_Orphans And FindMapElement(SeenDst(), Str(vLbl)) = 0
              SeenDst(Str(vLbl)) = 1
              If Links$ <> "" : Links$ + ", " : EndIf
              Links$ + BrName(Str(vLbl))
            EndIf
            eIdx = Idx\CallEdges(eIdx)\NextIdx
          Wend
        Next
        If Links$ <> "" : Out$ + " -> [" + Links$ + "]" : EndIf
      EndIf
      Out$ + #CRLF$
      If HasFilter
        GrpCnt = 0
        For u = 0 To Idx\NodeCount - 1
          If Idx\Nodes(u)\Label <> Branches()\BranchID : Continue : EndIf
          If FileFilt$ <> "" And IPC_MatchFile(Idx\Nodes(u)\FileName, FileFilt$) = #False : Continue : EndIf
          If MaxRes > 0 And GrpCnt >= MaxRes : Out$ + "  ... (MAX:" + Str(MaxRes) + ")" + #CRLF$ : Break : EndIf
          GrpCnt + 1
          Out$ + "  - " + Idx\Nodes(u)\DisplayName + " (In:" + Str(Idx\Nodes(u)\InDeg) + " Out:" + Str(Idx\Nodes(u)\OutDeg) + " | " + Str(Idx\Nodes(u)\LineCount) + "L | " + GetFilePart(Idx\Nodes(u)\FileName) + ":L." + Str(Idx\Nodes(u)\Line1) + ")" + #CRLF$
        Next
      EndIf
    Next
    If Compact$ <> "" : Out$ + "- [" + CatTag$ + "] " + Compact$ + #CRLF$ : EndIf
  Next
  ;
  ; Rank common helpers before private helpers by descending InDeg with signatures and extracted '; Role:' summaries
  ReDim HKeys(Idx\NodeCount - 1)
  For u = 0 To Idx\NodeCount - 1
    If Idx\Nodes(u)\Label < 0 Or FindMapElement(BrCat(), Str(Idx\Nodes(u)\Label)) = 0 Or BR_IsHelperRole(BrCat()) = #False : Continue : EndIf
    If FileFilt$ <> "" And IPC_MatchFile(Idx\Nodes(u)\FileName, FileFilt$) = #False : Continue : EndIf
    IsCommon = Bool(BrCat() = #BR_Cat_Helpers)
    If IsCommon : CatTag$ = "helpers" : Else : CatTag$ = "privatehelpers" : EndIf
    If LowArg$ <> "" And FindString(CatTag$, LowArg$) = 0 And FindString(LCase(Idx\Nodes(u)\DisplayName), LowArg$) = 0 And FindString(LCase(BrName(Str(Idx\Nodes(u)\Label))), LowArg$) = 0
      Continue
    EndIf
    Key = IsCommon : DegKey = Idx\Nodes(u)\InDeg & $FFFFF
    HKeys(HCnt) = (Key << 40) | (DegKey << 20) | (u & $FFFFF)
    HCnt + 1
  Next
  If HCnt > 1 : SortArray(HKeys(), #PB_Sort_Descending, 0, HCnt - 1) : EndIf
  If HCnt > 0
    Shown + HCnt
    Limit = MaxRes : If Limit <= 0 : Limit = 25 : EndIf
    If Limit > HCnt : Limit = HCnt : EndIf
    Out$ + "HELPERS (REUSE - DO NOT REINVENT — Top " + Str(Limit) + "/" + Str(HCnt) + "):" + #CRLF$
    For i = 0 To Limit - 1
      u = HKeys(i) & $FFFFF
      Decl$ = Idx\Nodes(u)\DisplayName : Desc$ = ""
      If Idx\Nodes(u)\ElemFixedID > 0 And SelectPBBElement(Idx\Nodes(u)\ElemFixedID)
        Decl$ = Trim(ReplaceString(ReplaceString(ElementList()\Declaration, #CR$, " "), #TAB$, " "))
        While FindString(Decl$, "  ") : Decl$ = ReplaceString(Decl$, "  ", " ") : Wend
        *Buf = GetPointedCodeFromFile(ElementList()\FileName, #False)
        If *Buf : Desc$ = PBBTH_ExtractBlockDesc(*Buf, ElementList()\StartingPos, ElementList()\EndingPos) : EndIf
      EndIf
      Out$ + "- " + Left(Decl$, 110) + " ["
      If BrCat(Str(Idx\Nodes(u)\Label)) = #BR_Cat_PrivateHelpers : Out$ + "Priv|" : EndIf
      Out$ + "In:" + Str(Idx\Nodes(u)\InDeg) + "|" + GetFilePart(Idx\Nodes(u)\FileName) + "]"
      If Desc$ <> "" : Out$ + ": " + Left(Desc$, 95) : EndIf
      Out$ + #CRLF$
    Next
  EndIf
  If *SavedElem : ChangeCurrentElement(ElementList(), *SavedElem) : Else : ResetList(ElementList()) : EndIf
  If Shown = 0 : ProcedureReturn "=== BRANCHES — No match ===" : EndIf
  ProcedureReturn RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
;
Procedure IPC_ApplyFileOverride(RealPath$, SourcePath$, *LastSearch.SearchDetails = 0)
  ;
  ; Role: Temporarily replaces the in-memory code buffer and AST elements of 'RealPath$' with the contents
  ;       of 'SourcePath$' without triggering UI refreshes, allowing IPC queries (e.g. REDUNDANCY) to inspect
  ;       simulated PBPatch sandbox files and cleanly restore the real disk file afterward.
  ;
  Protected OldContent.String
  ;
  If IsFileInMemory(RealPath$) = #False : ProcedureReturn #False : EndIf
  OldContent\s = PBB_FileListing()\FileContentInList\s
  If ReadCodeFromFile(SourcePath$, PBB_FileListing()\FileContentInList) = #False
    PBB_FileListing()\FileContentInList\s = OldContent\s
    ProcedureReturn #False
  EndIf
  PBB_FileListing()\FileLCaseContentInList\s = LCase(PBB_FileListing()\FileContentInList\s)
  EraseObsoleteElementsContents(RealPath$)
  PartialUpdateOfCode(OldContent, PBB_FileListing()\FileContentInList, RealPath$)
  ResetPBBAnalysisCaches()
  If ExplorationState <> #ExplorationState_Completed And ListSize(PBB_FileListing()) > 0
    ManagePBBBackgroundTasks(#BackgroundExplorationHasPriority, *LastSearch)
  EndIf
  ProcedureReturn #True
EndProcedure
;
Procedure.s IPC_HandleQuery(Payload$, *LastSearch.SearchDetails = 0)
  ;
  ; Role: Executes a '@@PB_IPC_QUERY' payload received from PBPatch without stealing window focus.
  ;       Prompts the user only when PBBrowser already holds a DIFFERENT open project, returning
  ;       '@@PB_IPC_DECLINED' if the user declines switching projects.
  ;
  Protected NewList Reqs.IPC_SubReq()
  Protected NewMap Overrides.s()
  Protected Hit.IPC_Hit
  Protected Norm$, Line$, Tr$, Low$, ReqProj$, CurProj$, Seg$, K$, V$, FirstSeg$, CmdTok$, Ans$, Stat$, Out$
  Protected LineCnt, i, p, ColonPos, sLine, eLine
  Protected *Sub.IPC_SubReq
  ;
  Norm$   = ReplaceString(ReplaceString(Payload$, #CRLF$, #CR$), #LF$, #CR$)
  LineCnt = CountString(Norm$, #CR$) + 1
  For i = 1 To LineCnt
    Line$ = StringField(Norm$, i, #CR$)
    Tr$   = Trim(Line$)
    Low$  = LCase(Tr$)
    If Left(Low$, 14) = "@@pb_ipc_query"
      For p = 2 To CountString(Tr$, "|") + 1
        Seg$     = Trim(StringField(Tr$, p, "|"))
        ColonPos = FindString(Seg$, ":")
        If ColonPos > 1
          K$ = LCase(Trim(Left(Seg$, ColonPos - 1)))
          V$ = Trim(Mid(Seg$, ColonPos + 1))
          If K$ = "project" : ReqProj$ = V$ : EndIf
        EndIf
      Next
    ElseIf Low$ = "@@end"
      Break
    ElseIf Left(Low$, 10) = "@@override"
      Seg$ = Trim(Mid(Tr$, 11))
      If Left(Seg$, 1) = ":" : Seg$ = Trim(Mid(Seg$, 2)) : EndIf
      ColonPos = FindString(Seg$, "=>")
      If ColonPos > 1
        K$ = Trim(Left(Seg$, ColonPos - 1))
        V$ = Trim(Mid(Seg$, ColonPos + 2))
        If K$ <> "" And V$ <> "" And FileSize(V$) >= 0
          Overrides(K$) = V$
        EndIf
      EndIf
    ElseIf Left(Low$, 5) = "@@get"
      Seg$ = Trim(Mid(Tr$, 6))
      If Left(Seg$, 1) = ":" : Seg$ = Trim(Mid(Seg$, 2)) : EndIf
      AddElement(Reqs())
      *Sub      = @Reqs()
      *Sub\ID$  = "Q" + Str(ListSize(Reqs()))
      FirstSeg$ = Trim(StringField(Seg$, 1, "|"))
      ColonPos  = FindString(FirstSeg$, ":")
      If ColonPos > 0
        *Sub\Cmd$ = UCase(Trim(Left(FirstSeg$, ColonPos - 1)))
        *Sub\Arg$ = Trim(Mid(FirstSeg$, ColonPos + 1))
      Else
        CmdTok$   = StringField(FirstSeg$, 1, " ")
        *Sub\Cmd$ = UCase(CmdTok$)
        *Sub\Arg$ = Trim(Mid(FirstSeg$, Len(CmdTok$) + 1))
      EndIf
      If *Sub\Cmd$ = "FILE" And *Sub\Arg$ <> "" : *Sub\FileRaw$ = *Sub\Arg$ : EndIf
      For p = 2 To CountString(Seg$, "|") + 1
        V$       = Trim(StringField(Seg$, p, "|"))
        ColonPos = FindString(V$, ":")
        If ColonPos > 1
          K$ = LCase(Trim(Left(V$, ColonPos - 1)))
          V$ = Trim(Mid(V$, ColonPos + 1))
          Select K$
            Case "file", "target"  : *Sub\FileRaw$   = V$
            Case "occ"             : *Sub\Occ        = Val(V$)
            Case "id"              : *Sub\ID$        = V$
            Case "minscore"        : *Sub\MinScore   = Val(V$)
            Case "max", "maxresults" : *Sub\MaxResults = Val(V$)
          EndSelect
        EndIf
      Next
    EndIf
  Next
  ;
  CurProj$ = PBBCurrentProject$
  If CurProj$ = "" : CurProj$ = PBBFicPrincipalPB$ : EndIf
  If ReqProj$ <> "" And FileSize(ReqProj$) >= 0
    If CurProj$ = "" Or ListSize(PBB_FileListing()) = 0 Or IPC_IsSameProject(ReqProj$) = #False
      PBBEditorSourceFile$ = ReqProj$
      PBBUpdateMainFile(ReqProj$)
    Else
      UpdateAllFilesInMemory()
    EndIf
  ElseIf ListSize(PBB_FileListing()) > 0
    UpdateAllFilesInMemory()
  EndIf
  ;
  If ExplorationState <> #ExplorationState_Completed And ListSize(PBB_FileListing()) > 0
    ManagePBBBackgroundTasks(#BackgroundExplorationHasPriority, *LastSearch)
  EndIf
  ;
  ForEach Overrides()
    IPC_ApplyFileOverride(MapKey(Overrides()), Overrides(), *LastSearch)
  Next
  ;
  ForEach Reqs()
    If SendPipeKeepAlive() = #False : Break : EndIf
    Select Reqs()\Cmd$
      Case "PROJECT_FILES" : Ans$ = IPC_FormatProjectFiles()
      Case "TREE"          : Ans$ = IPC_FormatTree()
      Case "SIGNATURES" : Ans$ = IPC_FormatSignatures(Reqs()\FileRaw$)
      Case "DECLARES"   : Ans$ = IPC_FormatDeclares(Reqs()\FileRaw$)
      Case "XREF"       : Ans$ = IPC_FormatXRef(Reqs()\Arg$, Reqs()\FileRaw$)
      Case "CALLEES"    : Ans$ = IPC_FormatCalleesOrCallers("CALLEES", Reqs()\Arg$, Reqs()\FileRaw$, Reqs()\Occ)
      Case "CALLERS"    : Ans$ = IPC_FormatCalleesOrCallers("CALLERS", Reqs()\Arg$, Reqs()\FileRaw$, Reqs()\Occ)
      Case "VARS"        : Ans$ = IPC_FormatVars(Reqs()\Arg$, Reqs()\FileRaw$, Reqs()\Occ)
      Case "RENAME_HITS" : Ans$ = IPC_FormatRenameHits(Reqs()\Arg$, Reqs()\FileRaw$, Reqs()\Occ)
      Case "REDUNDANCY"  : Ans$ = IPC_FormatRedundancy(Reqs()\FileRaw$, Reqs()\MinScore, Reqs()\MaxResults, Overrides())
      Case "OVERLAP"     : Ans$ = IPC_FormatRedundancy(Reqs()\FileRaw$, Reqs()\MinScore, Reqs()\MaxResults, Overrides(), #True)
      Case "DEADCODE"    : Ans$ = IPC_FormatDeadCode(Reqs()\FileRaw$, Reqs()\MaxResults)
      Case "BRANCHES"    : Ans$ = IPC_FormatBranches(Reqs()\Arg$, Reqs()\FileRaw$, Reqs()\MaxResults)
      Case "LOCATE"
        If IPC_ResolveElement(Reqs()\Arg$, Reqs()\FileRaw$, Reqs()\Occ, @Hit)
          sLine = GetNoLineFromFilenameAndPos(Hit\FilePath$, Hit\StartPos)
          eLine = GetNoLineFromFilenameAndPos(Hit\FilePath$, Hit\EndPos)
          Ans$  = "FILE: " + ST_GetDisplayFilePath(Hit\FilePath$) + #CRLF$ + "LINES: " + Str(sLine) + ".." + Str(eLine) + #CRLF$ + "NAME: " + Hit\ElemName$
        Else
          Ans$ = "ERROR: Element '" + Reqs()\Arg$ + "' was not found in PBBrowser AST."
        EndIf
      Default
        Ans$ = "ERROR: Unsupported IPC query command '" + Reqs()\Cmd$ + "'."
    EndSelect
    If Left(Ans$, 6) = "ERROR:" : Stat$ = "FAIL" : Else : Stat$ = "OK" : EndIf
    Out$ + "@@ANS: " + Reqs()\ID$ + " | STATUS: " + Stat$ + #CRLF$ + Ans$ + #CRLF$ + "@@END_ANS" + #CRLF$
  Next
  ;
  ForEach Overrides()
    IPC_ApplyFileOverride(MapKey(Overrides()), MapKey(Overrides()), *LastSearch)
  Next
  ;
  ProcedureReturn "@@PB_IPC_OK" + #CRLF$ + RTrim(RTrim(Out$, #LF$), #CR$)
EndProcedure
; IDE Options = PureBasic 6.50 (Windows - x64)
; CursorPosition = 962
; FirstLine = 927
; Folding = ---
; EnableXP
; DPIAware
; UseMainFile = ..\..\PBBrowser.pb