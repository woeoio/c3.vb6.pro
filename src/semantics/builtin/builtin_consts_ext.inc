// builtin_consts_ext.inc - registerBuiltins 的扩展常量注册段（函数体片段）
// 由 src/semantics/semantic_analyzer_builtin.cpp 拆出（2026-09-17），在函数体内被
// #include，非独立文件。内容 = 原文件第 298~503 行，逐行未改（P21-25 / P22 / P23-04）。
// 依赖上一片段定义的 addConst / addStrConst，必须排在它之后 include。


    // P22: Shell constants (for Shell function window style)
    addConst("vbHide", Vb6Type::Long, 0);
    addConst("vbNormalFocus", Vb6Type::Long, 1);
    addConst("vbMinimizedFocus", Vb6Type::Long, 2);
    addConst("vbMaximizedFocus", Vb6Type::Long, 3);
    addConst("vbNormalNoFocus", Vb6Type::Long, 4);
    addConst("vbMinimizedNoFocus", Vb6Type::Long, 6);
    // P22: Date format constants (for FormatDateTime)
    addConst("vbGeneralDate", Vb6Type::Long, 0);
    addConst("vbLongDate", Vb6Type::Long, 1);
    addConst("vbShortDate", Vb6Type::Long, 2);
    addConst("vbLongTime", Vb6Type::Long, 3);
    addConst("vbShortTime", Vb6Type::Long, 4);
    // P22: System color constants (OLE system colors)
    addConst("vbScrollBars", Vb6Type::Long, -2147483648LL);
    addConst("vbDesktop", Vb6Type::Long, -2147483647LL);
    addConst("vbActiveTitleBar", Vb6Type::Long, -2147483646LL);
    addConst("vbInactiveTitleBar", Vb6Type::Long, -2147483645LL);
    addConst("vbMenu", Vb6Type::Long, -2147483644LL);
    addConst("vbWindowBackground", Vb6Type::Long, -2147483643LL);
    addConst("vbWindowFrame", Vb6Type::Long, -2147483642LL);
    addConst("vbMenuText", Vb6Type::Long, -2147483641LL);
    addConst("vbTitleBarText", Vb6Type::Long, -2147483639LL);
    // Fix 131: vbWindowTitle (0x80000008) 缺失; b987: vbWindowText 按 VBRUN.SystemColorConstants
    // 回归 -2147483640 (0x80000008)，此前误记成 vbTitleBarText 的 -2147483639。
    addConst("vbWindowTitle", Vb6Type::Long, -2147483640LL);
    addConst("vbWindowText", Vb6Type::Long, -2147483640LL);
    addConst("vbActiveBorder", Vb6Type::Long, -2147483638LL);
    addConst("vbInactiveBorder", Vb6Type::Long, -2147483637LL);
    addConst("vbApplicationWorkspace", Vb6Type::Long, -2147483636LL);
    addConst("vbHighlight", Vb6Type::Long, -2147483635LL);
    addConst("vbHighlightText", Vb6Type::Long, -2147483634LL);
    addConst("vbButtonFace", Vb6Type::Long, -2147483633LL);
    addConst("vbButtonShadow", Vb6Type::Long, -2147483632LL);
    addConst("vbGrayText", Vb6Type::Long, -2147483631LL);
    addConst("vbButtonText", Vb6Type::Long, -2147483630LL);
    addConst("vbInactiveCaptionText", Vb6Type::Long, -2147483629LL);
    addConst("vb3DHighlight", Vb6Type::Long, -2147483628LL);
    addConst("vb3DDKShadow", Vb6Type::Long, -2147483627LL);
    addConst("vb3DLight", Vb6Type::Long, -2147483626LL);
    // Fix 131: 原表 vb3DFace=-2147483625 / vb3DShadow=-2147483624 整体错位 ——
    // 那两个值其实是 vbInfoText/vbInfoBackground (淡黄), 导致仪表 Caption2
    // "Band/Visitors/Volume" 渲染成淡黄色而非 vb3DShadow 深灰。
    addConst("vbInfoText", Vb6Type::Long, -2147483625LL);       // 0x80000017
    addConst("vbInfoBackground", Vb6Type::Long, -2147483624LL); // 0x80000018
    addConst("vb3DFace", Vb6Type::Long, -2147483633LL);         // 0x8000000F = vbButtonFace
    addConst("vb3DShadow", Vb6Type::Long, -2147483632LL);       // 0x80000010 = vbButtonShadow
    // P22: IME status constants
    addConst("vbIMEModeNoControl", Vb6Type::Long, 0);
    addConst("vbIMEModeOn", Vb6Type::Long, 1);
    addConst("vbIMEModeOff", Vb6Type::Long, 2);
    addConst("vbIMEModeDisable", Vb6Type::Long, 3);
    addConst("vbIMEModeHiragana", Vb6Type::Long, 4);
    addConst("vbIMEModeKatakana", Vb6Type::Long, 5);
    addConst("vbIMEModeKatakanaHalf", Vb6Type::Long, 6);
    addConst("vbIMEModeAlphaFull", Vb6Type::Long, 7);
    addConst("vbIMEModeAlpha", Vb6Type::Long, 8);
    addConst("vbIMEModeHangulFull", Vb6Type::Long, 9);
    addConst("vbIMEModeHangul", Vb6Type::Long, 10);

    // P22-09: Printer constants
    addConst("vbPRORPortrait", Vb6Type::Long, 1);        // Printer orientation: Portrait
    addConst("vbPRORLandscape", Vb6Type::Long, 2);       // Printer orientation: Landscape
    addConst("vbPRPQDraft", Vb6Type::Long, -1);          // Print quality: Draft
    addConst("vbPRPQLow", Vb6Type::Long, -2);            // Print quality: Low
    addConst("vbPRPQMedium", Vb6Type::Long, -3);         // Print quality: Medium
    addConst("vbPRPQHigh", Vb6Type::Long, -4);           // Print quality: High
    addConst("vbPRCMMillimeters", Vb6Type::Long, 1);     // Page scale: Millimeters
    addConst("vbPRCMCentimeters", Vb6Type::Long, 2);     // Page scale: Centimeters
    addConst("vbPRCMInches", Vb6Type::Long, 3);          // Page scale: Inches
    addConst("vbPRCMCharacters", Vb6Type::Long, 4);      // Page scale: Characters
    addConst("vbPRBPSingle", Vb6Type::Long, 1);          // Binary performation: Single
    addConst("vbPRBPSDouble", Vb6Type::Long, 2);         // Binary performation: Double
    addConst("vbPRBPTriple", Vb6Type::Long, 3);          // Binary performation: Triple
    addConst("vbPRDPHorizontal", Vb6Type::Long, 2);      // Duplex: Horizontal (DMDUP_HORIZONTAL) — Fix 214: 原记 1，错
    addConst("vbPRDPVertical", Vb6Type::Long, 3);        // Duplex: Vertical (DMDUP_VERTICAL) — Fix 214: 原记 2，错

    // Fix 214: Printer ColorMode / Duplex 缺族 + 订正
    //
    // 上面 P22-09 的 Duplex 两枚把值写错了 (Horizontal 记 1 / Vertical 记 2) —— 手册是
    // 一套 0/1/2/3 的枚举，缺了 **0 (PrinterDefault)** 与 **1 (Simplex)** 两个位置，
    // 所以整族往前挪了一格。逐值对照 Win32 DEVMODE.dmDuplex 也是同一个序:
    //   DMDUP_SIMPLEX=1, DMDUP_HORIZONTAL=2, DMDUP_VERTICAL=3。
    // 仓库内独立佐证: tests/dbgdlg/cDlg.cls 的 `cdeDuplexConstants` 枚举写的就是
    //   vbPRDPPrinterDefault=0, vbPRDPSimplex=1, vbPRDPHorizontal=2, vbPRDPVertical=3。
    // 另: ColorMode 整族 (vbPRCM*) 之前完全没进表 —— 暴露面是 ComCtlsDemo 的
    //   Builds/CommonDialog.cls: 它拿 vbPRCMMonochrome / vbPRCMColor 当**数组上界**用,
    //   语义层不认识 ⇒ 发码层发裸标识符 ⇒ C2065 每 TU 3 条 × 111 TU = 333 条,
    //   外加同址 C2057「应输入常量表达式」333 条, cl 到 C1003 提前收摊。
    // 值取自 MSDN "Printer Object Constants" (aa243034) ColorMode / Duplex 两张表。
    // ⚠ 注意与上面 P22-09 几条**名字可疑**的条目区分 (vbPRCMMillimeters 等 7 枚,
    //   VB6 的 Printer 常数表里没有这些名字; 真正同名族是 unprefixed 的 vbMillimeters
    //   ~ vbCentimeters, 已在本文件 :262 一带有正确值)。本轮不动它们, 另案清理。
    addConst("vbPRCMMonochrome", Vb6Type::Long, 1);      // ColorMode: Monochrome (DMCOLOR_MONOCHROME)
    addConst("vbPRCMColor", Vb6Type::Long, 2);           // ColorMode: Color (DMCOLOR_COLOR)
    addConst("vbPRDPSimplex", Vb6Type::Long, 1);         // Duplex: Simplex (DMDUP_SIMPLEX)

    // Fix 211: PrinterObjectConstants 的 PaperSize (vbPRPS*) 与 PaperBin (vbPRBN*) 两族
    // 从未进过这张表 —— 上面 P22-09 那一批只铺了 Orientation / PrintQuality / PageScale /
    // BinaryPerforation / Duplex 五族，PaperSize 与 PaperBin 漏了。
    // 暴露面: ComCtlsDemo 的 Builds/CommonDialog.cls 拿 PaperSize 常量当**数组上界/枚举
    // 初值**用，语义层不认识 ⇒ 发码层照名发出裸标识符 ⇒ 生成的 C 里 C2065「未声明的
    // 标识符」+ C2057「应输入常量表达式」，一个工程 5660+5550 条，cl 到 C1003 提前收摊。
    // 这一格是「三处答案」哨兵 (scripts/check_builtin_const_authority.ps1) 的 C2 条:
    // 常量必须住在**表**里，不许只在发码折叠里再写第二份 —— 所以只往这里加，不动折叠。
    // 值取自 MSDN "Printer Object Constants" / PaperSize 属性手册 (docs 同口径)。
    // ⚠ EnvC5=28 而 EnvC3=29 / EnvC4=30 —— **不是笔误**，手册就是这个序 (DMPAPER_ENV_C5=28)，
    //   别按字面把它"理顺"成 27/28/29。
    addConst("vbPRPSLetter", Vb6Type::Long, 1);            // Letter, 8 1/2 x 11 in
    addConst("vbPRPSLetterSmall", Vb6Type::Long, 2);       // Letter Small
    addConst("vbPRPSTabloid", Vb6Type::Long, 3);           // Tabloid, 11 x 17 in
    addConst("vbPRPSLedger", Vb6Type::Long, 4);            // Ledger, 17 x 11 in
    addConst("vbPRPSLegal", Vb6Type::Long, 5);             // Legal, 8 1/2 x 14 in
    addConst("vbPRPSStatement", Vb6Type::Long, 6);         // Statement, 5 1/2 x 8 1/2 in
    addConst("vbPRPSExecutive", Vb6Type::Long, 7);         // Executive, 7 1/2 x 10 1/2 in
    addConst("vbPRPSA3", Vb6Type::Long, 8);                // A3, 297 x 420 mm
    addConst("vbPRPSA4", Vb6Type::Long, 9);                // A4, 210 x 297 mm
    addConst("vbPRPSA4Small", Vb6Type::Long, 10);          // A4 Small
    addConst("vbPRPSA5", Vb6Type::Long, 11);               // A5, 148 x 210 mm
    addConst("vbPRPSB4", Vb6Type::Long, 12);               // B4, 250 x 354 mm
    addConst("vbPRPSB5", Vb6Type::Long, 13);               // B5, 182 x 257 mm
    addConst("vbPRPSFolio", Vb6Type::Long, 14);            // Folio, 8 1/2 x 13 in
    addConst("vbPRPSQuarto", Vb6Type::Long, 15);           // Quarto, 215 x 275 mm
    addConst("vbPRPS10x14", Vb6Type::Long, 16);            // 10 x 14 in
    addConst("vbPRPS11x17", Vb6Type::Long, 17);            // 11 x 17 in
    addConst("vbPRPSNote", Vb6Type::Long, 18);             // Note, 8 1/2 x 11 in
    addConst("vbPRPSEnv9", Vb6Type::Long, 19);             // Envelope #9
    addConst("vbPRPSEnv10", Vb6Type::Long, 20);            // Envelope #10
    addConst("vbPRPSEnv11", Vb6Type::Long, 21);            // Envelope #11
    addConst("vbPRPSEnv12", Vb6Type::Long, 22);            // Envelope #12
    addConst("vbPRPSEnv14", Vb6Type::Long, 23);            // Envelope #14
    addConst("vbPRPSCSheet", Vb6Type::Long, 24);           // C size sheet
    addConst("vbPRPSDSheet", Vb6Type::Long, 25);           // D size sheet
    addConst("vbPRPSESheet", Vb6Type::Long, 26);           // E size sheet
    addConst("vbPRPSEnvDL", Vb6Type::Long, 27);            // Envelope DL, 110 x 220 mm
    addConst("vbPRPSEnvC5", Vb6Type::Long, 28);            // Envelope C5, 162 x 229 mm
    addConst("vbPRPSEnvC3", Vb6Type::Long, 29);            // Envelope C3, 324 x 458 mm
    addConst("vbPRPSEnvC4", Vb6Type::Long, 30);            // Envelope C4, 229 x 324 mm
    addConst("vbPRPSEnvC6", Vb6Type::Long, 31);            // Envelope C6, 114 x 162 mm
    addConst("vbPRPSEnvC65", Vb6Type::Long, 32);           // Envelope C65, 114 x 229 mm
    addConst("vbPRPSEnvB4", Vb6Type::Long, 33);            // Envelope B4, 250 x 353 mm
    addConst("vbPRPSEnvB5", Vb6Type::Long, 34);            // Envelope B5, 176 x 250 mm
    addConst("vbPRPSEnvB6", Vb6Type::Long, 35);            // Envelope B6, 176 x 125 mm
    addConst("vbPRPSEnvItaly", Vb6Type::Long, 36);         // Envelope, 110 x 230 mm
    addConst("vbPRPSEnvMonarch", Vb6Type::Long, 37);       // Envelope Monarch
    addConst("vbPRPSEnvPersonal", Vb6Type::Long, 38);      // Envelope, 3 5/8 x 6 1/2 in
    addConst("vbPRPSFanfoldUS", Vb6Type::Long, 39);        // U.S. Standard Fanfold
    addConst("vbPRPSFanfoldStdGerman", Vb6Type::Long, 40); // German Standard Fanfold
    addConst("vbPRPSFanfoldLglGerman", Vb6Type::Long, 41); // German Legal Fanfold
    addConst("vbPRPSUser", Vb6Type::Long, 256);            // User-defined (DMPAPER_USER)
    addConst("vbPRBNUpper", Vb6Type::Long, 1);             // Upper bin
    addConst("vbPRBNLower", Vb6Type::Long, 2);             // Lower bin
    addConst("vbPRBNMiddle", Vb6Type::Long, 3);            // Middle bin
    addConst("vbPRBNManual", Vb6Type::Long, 4);            // Manual insertion per sheet
    addConst("vbPRBNEnvelope", Vb6Type::Long, 5);          // Envelope feeder
    addConst("vbPRBNEnvManual", Vb6Type::Long, 6);         // Envelope feeder, manual insertion
    addConst("vbPRBNAuto", Vb6Type::Long, 7);              // (Default) current default bin
    addConst("vbPRBNTractor", Vb6Type::Long, 8);           // Tractor feeder
    addConst("vbPRBNSmallFmt", Vb6Type::Long, 9);          // Small paper feeder
    addConst("vbPRBNLargeFmt", Vb6Type::Long, 10);         // Large paper bin
    addConst("vbPRBNLargeCapacity", Vb6Type::Long, 11);    // Large capacity feeder
    addConst("vbPRBNCassette", Vb6Type::Long, 14);         // Attached cassette cartridge

    // P22-09: Other missing constants
    addConst("vbUseSystem", Vb6Type::Long, 0);            // VB6 = 0（用 NLS API 设置）；原记 -1 是把它和 vbUseCompareOption(-1) 混了
    addConst("vbUseCompareOption", Vb6Type::Long, -1);   // Use Option Compare setting
    addConst("Win16", Vb6Type::Long, 0);                  // Obsolete: always False
    addConst("Win32", Vb6Type::Long, -1);                 // True on 32-bit Windows
    addConst("vbDot", Vb6Type::Long, 2);                  // VBRUN.DrawStyleConstants.vbDot (b987; 旧 46 是 '.' 的码位)


    // P22-09: MsgBox additional constants
    addConst("vbMsgBoxHelpButton", Vb6Type::Long, 16384); // &H4000


    // --- P23-04: Low-frequency constants (85 additions) ---

    // VbCallType (CallType) — values from msvbvm60 TYPELIB resource #1 (VBA.VbCallType):
    // exactly the COM DISPATCH_* flags (1=method, 2=propertyget, 4=propertyput, 8=propertyputref).
    addConst("vbMethod", Vb6Type::Long, 1);
    addConst("vbGet", Vb6Type::Long, 2);
    addConst("vbLet", Vb6Type::Long, 4);
    addConst("vbSet", Vb6Type::Long, 8);

    // VbCalendar

    // VbQueryClose

    // Clipboard format constants
    addConst("vbCFText", Vb6Type::Long, 1);
    addConst("vbCFBitmap", Vb6Type::Long, 2);
    addConst("vbCFMetafile", Vb6Type::Long, 3);
    addConst("vbCFDIB", Vb6Type::Long, 8);
    addConst("vbCFPalette", Vb6Type::Long, 9);
    addConst("vbCFRTF", Vb6Type::Long, -16639);       // &HFFFFBF01
    addConst("vbCFEMetafile", Vb6Type::Long, 14);
    addConst("vbCFFiles", Vb6Type::Long, 15);         // CF_HDROP; PhotoDemon 的 Data.GetFormat(vbCFFiles)

    // AsyncRead StatusCode 常量（VB6 Reference: StatusCode Property）
    addConst("vbAsyncStatusCodeError", Vb6Type::Long, 0);              // aiGIFuc ucAniGIF.ctl
    addConst("vbAsyncStatusCodeFindingResource", Vb6Type::Long, 1);
    addConst("vbAsyncStatusCodeConnecting", Vb6Type::Long, 2);
    addConst("vbAsyncStatusCodeRedirecting", Vb6Type::Long, 3);
    addConst("vbAsyncStatusCodeBeginDownloadData", Vb6Type::Long, 4);
    addConst("vbAsyncStatusCodeDownloadingData", Vb6Type::Long, 5);
    addConst("vbAsyncStatusCodeEndDownloadData", Vb6Type::Long, 6);   // pdDownload.ctl 唯一用到的一枚
    addConst("vbAsyncStatusCodeUsingCachedCopy", Vb6Type::Long, 10);

    // DriveType constants
    addConst("vbDriveTypeRemovable", Vb6Type::Long, 1);
    addConst("vbDriveTypeFixed", Vb6Type::Long, 2);
    addConst("vbDriveTypeNetwork", Vb6Type::Long, 3);
    addConst("vbDriveTypeCDRom", Vb6Type::Long, 4);
    addConst("vbDriveTypeRAMDisk", Vb6Type::Long, 5);

    // VbAppWinStyle
    addConst("vbAppWinStyleNormal", Vb6Type::Long, 1);
    addConst("vbAppWinStyleMinimize", Vb6Type::Long, 2);
    addConst("vbAppWinStyleMaximize", Vb6Type::Long, 3);

    // VbIMEStatus — values from msvbvm60 TYPELIB resource #1 (VBA.VbIMEStatus).
    // The typelib defines 20 members (the vbIME* names below + the vbIMEMode* aliases
    // registered above). Keep the four legacy C3-only aliases (vbIMEKatakana etc.) after
    // the typelib members so existing C3 sources keep compiling; see ai/119.
    addConst("vbIMENoOp", Vb6Type::Long, 0);
    addConst("vbIMEOn", Vb6Type::Long, 1);
    addConst("vbIMEOff", Vb6Type::Long, 2);
    addConst("vbIMEDisable", Vb6Type::Long, 3);
    addConst("vbIMEHiragana", Vb6Type::Long, 4);
    addConst("vbIMEKatakanaDbl", Vb6Type::Long, 5);
    addConst("vbIMEKatakanaSng", Vb6Type::Long, 6);
    addConst("vbIMEAlphaDbl", Vb6Type::Long, 7);
    addConst("vbIMEAlphaSng", Vb6Type::Long, 8);
    // C3 legacy aliases (not in the VBA typelib)
    addConst("vbIMEKatakana", Vb6Type::Long, 5);
    addConst("vbIMEKatakanaHalf", Vb6Type::Long, 6);
    addConst("vbIMEAlphaFull", Vb6Type::Long, 7);
    addConst("vbIMEAlpha", Vb6Type::Long, 8);

    // Shape control constants
    addConst("vbShapeRectangle", Vb6Type::Long, 0);
    addConst("vbShapeSquare", Vb6Type::Long, 1);
    addConst("vbShapeOval", Vb6Type::Long, 2);
    addConst("vbShapeCircle", Vb6Type::Long, 3);
    addConst("vbShapeRoundedRectangle", Vb6Type::Long, 4);
    addConst("vbShapeRoundedSquare", Vb6Type::Long, 5);

    // BorderStyle (Shape/Line)
    addConst("vbTransparent", Vb6Type::Long, 0);
    addConst("vbBSSolid", Vb6Type::Long, 1);
    addConst("vbBSDash", Vb6Type::Long, 2);
    addConst("vbBSDot", Vb6Type::Long, 3);
    addConst("vbBSDashDot", Vb6Type::Long, 4);
    addConst("vbBSDashDotDot", Vb6Type::Long, 5);
    addConst("vbBSInsideSolid", Vb6Type::Long, 6);

    // Fix 214: 控件族常量的三处缺口 —— OLE 拖放 / Form·TextBox BorderStyle / DrawStyle /
    // MultiSelect。都是 ComCtlsDemo 在**赋值与比较**里逐处用到的真 VB6 内在常量, 表里没有
    // ⇒ 发码层不发常量值而发裸标识符 ⇒ C2065 (实测 vbOLEDragManual 41 处 / vbOLEDragAutomatic
    // 39 / vbBSNone 23 / vbMultiSelectNone 22 / vbOLEDropAutomatic 6 / vbInvisible 5 /
    // vbSolid 5 / vbMultiSelectSimple 4 / vbMultiSelectExtended 4)。
    // 值取自 MSDN: OLEDragMode 属性 (aa245845) / OLEDropMode 属性 (aa245847) /
    // BorderStyle Constants (ms855749) / DrawStyle 属性 (aa234894) / ListBox MultiSelect。
    // ⚠ 这几族**在手册里是分开的表**, 别按前缀归并:
    //   - OLEDragMode 与 OLEDropMode 起点不同 (Manual 在拖侧是 0、在放侧是 1);
    //   - `vbBS*` 有两族: Form/TextBox 的 (vbBSNone=0 …) 与 Shape/Line 的
    //     (vbTransparent=0, vbBSSolid=1 …), 上面那一组是后者;
    //   - DrawStyle 的 vbInvisible 是 **5** 不是 1 (1 是 vbDash)。
    //   - 放侧的 vbOLEDropNone=0 / vbOLEDropManual=1 已在 builtin_consts.inc:223 一带。
    addConst("vbOLEDragManual", Vb6Type::Long, 0);       // OLEDragMode: manual (OLEDrag method)
    addConst("vbOLEDragAutomatic", Vb6Type::Long, 1);    // OLEDragMode: automatic
    addConst("vbOLEDropAutomatic", Vb6Type::Long, 2);    // OLEDropMode: automatic accept
    addConst("vbBSNone", Vb6Type::Long, 0);              // BorderStyle (Form/TextBox/Frame): none
    addConst("vbSolid", Vb6Type::Long, 0);               // DrawStyle: solid (default)
    addConst("vbInvisible", Vb6Type::Long, 5);           // DrawStyle: transparent line
    addConst("vbMultiSelectNone", Vb6Type::Long, 0);     // ListBox/ListView MultiSelect: none
    addConst("vbMultiSelectSimple", Vb6Type::Long, 1);   // MultiSelect: simple
    addConst("vbMultiSelectExtended", Vb6Type::Long, 2); // MultiSelect: extended (Ctrl/Shift)

    // FillStyle constants
    addConst("vbFSSolid", Vb6Type::Long, 0);
    addConst("vbFSTransparent", Vb6Type::Long, 1);
    addConst("vbFSHorizontalLine", Vb6Type::Long, 2);
    addConst("vbFSVerticalLine", Vb6Type::Long, 3);
    addConst("vbFSUpwardDiagonal", Vb6Type::Long, 4);
    addConst("vbFSDownwardDiagonal", Vb6Type::Long, 5);
    addConst("vbFSCross", Vb6Type::Long, 6);
    addConst("vbFSDiagonalCross", Vb6Type::Long, 7);

    // MousePointer constants
    addConst("vbDefault", Vb6Type::Long, 0);
    addConst("vbArrow", Vb6Type::Long, 1);
    addConst("vbCrosshair", Vb6Type::Long, 2);
    addConst("vbIbeam", Vb6Type::Long, 3);
    addConst("vbIconPointer", Vb6Type::Long, 4);
    addConst("vbSizePointer", Vb6Type::Long, 5);
    addConst("vbSizeNESW", Vb6Type::Long, 6);
    addConst("vbSizeNS", Vb6Type::Long, 7);
    addConst("vbSizeNWSE", Vb6Type::Long, 8);
    addConst("vbSizeWE", Vb6Type::Long, 9);
    addConst("vbUpArrow", Vb6Type::Long, 10);
    addConst("vbHourglass", Vb6Type::Long, 11);
    addConst("vbNoDrop", Vb6Type::Long, 12);
    addConst("vbArrowHourglass", Vb6Type::Long, 13);
    addConst("vbArrowQuestion", Vb6Type::Long, 14);
    addConst("vbSizeAll", Vb6Type::Long, 15);
    addConst("vbCustom", Vb6Type::Long, 99);

    // Alignment constants
    addConst("vbLeftJustify", Vb6Type::Long, 0);
    addConst("vbRightJustify", Vb6Type::Long, 1);
    addConst("vbCenter", Vb6Type::Long, 2);

    // ScrollBar constants
    addConst("vbSBNone", Vb6Type::Long, 0);
    addConst("vbSBHorizontal", Vb6Type::Long, 1);
    addConst("vbSBVertical", Vb6Type::Long, 2);
    addConst("vbSBBoth", Vb6Type::Long, 3);

    // ScaleMode constants
    addConst("vbTwips", Vb6Type::Long, 1);
    addConst("vbPoints", Vb6Type::Long, 2);
    addConst("vbPixels", Vb6Type::Long, 3);
    addConst("vbCharacters", Vb6Type::Long, 4);
    addConst("vbInches", Vb6Type::Long, 5);
    addConst("vbMillimeters", Vb6Type::Long, 6);
    addConst("vbCentimeters", Vb6Type::Long, 7);
    addConst("vbHimetric", Vb6Type::Long, 8);
    addConst("vbContainerPosition", Vb6Type::Long, 9);
    addConst("vbContainerSize", Vb6Type::Long, 10);
    addConst("vbUser", Vb6Type::Long, 0);

    // WindowState constants
    addConst("vbMinimized", Vb6Type::Long, 1);
    addConst("vbMaximized", Vb6Type::Long, 2);

    // Fix 056: CheckBox constants
    addConst("vbUnchecked", Vb6Type::Long, 0);
    addConst("vbChecked", Vb6Type::Long, 1);
    addConst("vbGrayed", Vb6Type::Long, 2);

    // AppLogValue / AppLogEventType constants (App.StartLogging / App.LogEvent)
    addConst("vbLogAuto", Vb6Type::Long, 0);
    addConst("vbLogOff", Vb6Type::Long, 1);
    addConst("vbLogToFile", Vb6Type::Long, 2);
    addConst("vbLogToNT", Vb6Type::Long, 3);

    // MSComctlLib.ViewConstants（ListView.View 枚举）：
    // CI runner 未注册 MSCOMCTL.OCX TypeLib 时，VBP 的 Object=...Mscomctl.ocx
    // 会报 VB4001，后续 lvwReport 等枚举名落入未声明标识符。数值与 MSComctlLib 2.0 一致。
    addConst("lvwIcon", Vb6Type::Long, 0);
    addConst("lvwSmallIcon", Vb6Type::Long, 1);
    addConst("lvwList", Vb6Type::Long, 2);
    addConst("lvwReport", Vb6Type::Long, 3);
    addConst("lvwTile", Vb6Type::Long, 4);

    // String constants (additional)
    addStrConst("vbNullString", "");


    // ==== VBRUN type library enum constants (msvbvm60.dll TYPELIB resource #3) ====
    // 账 #b986: VB6 Object Browser 的 VBRUN 库共 62 个枚举 / 593 枚成员；这里补齐原表
    // 缺失的 236 枚（值逐枚取自 msvbvm60.dll 资源 3 的 VAR_DESC 常量值；已剔除
    // addConstIfAbsent44 等既有项，避免 VB3002 重复声明）。
    // 枚举类型本身在语义层登记为内置 EnumType（见 common/vbrun_enums.hpp），故
    // `Enum.Member` / `VBRUN.Enum.Member` 走 per-enum 值表，不与这里裸名的历史值串台。

    // ---- VBRUN.PaletteModeConstants (6) ----
    addConst("vbPaletteModeHalftone", Vb6Type::Long, 0);
    addConst("vbPaletteModeUseZOrder", Vb6Type::Long, 1);
    addConst("vbPaletteModeCustom", Vb6Type::Long, 2);
    addConst("vbPaletteModeContainer", Vb6Type::Long, 3);
    addConst("vbPaletteModeNone", Vb6Type::Long, 4);
    addConst("vbPaletteModeObject", Vb6Type::Long, 5);

    // ---- VBRUN.AsyncStatusCodeConstants (5) ----
    addConst("vbAsyncStatusCodeSendingRequest", Vb6Type::Long, 11);
    addConst("vbAsyncStatusCodeMIMETypeAvailable", Vb6Type::Long, 13);
    addConst("vbAsyncStatusCodeCacheFileNameAvailable", Vb6Type::Long, 14);
    addConst("vbAsyncStatusCodeBeginSyncOperation", Vb6Type::Long, 15);
    addConst("vbAsyncStatusCodeEndSyncOperation", Vb6Type::Long, 16);

    // ---- VBRUN.ApplicationStartConstants (2) ----
    addConst("vbSModeStandalone", Vb6Type::Long, 0);
    addConst("vbSModeAutomation", Vb6Type::Long, 1);

    // ---- VBRUN.ComboBoxConstants (3) ----
    addConst("vbComboDropdown", Vb6Type::Long, 0);
    addConst("vbComboSimple", Vb6Type::Long, 1);
    addConst("vbComboDropdownList", Vb6Type::Long, 2);

    // ---- VBRUN.DataErrorConstants (2) ----
    addConst("vbDataErrContinue", Vb6Type::Long, 0);
    addConst("vbDataErrDisplay", Vb6Type::Long, 1);

    // ---- VBRUN.DataValidateConstants (12) ----
    addConst("vbDataActionCancel", Vb6Type::Long, 0);
    addConst("vbDataActionMoveFirst", Vb6Type::Long, 1);
    addConst("vbDataActionMovePrevious", Vb6Type::Long, 2);
    addConst("vbDataActionMoveNext", Vb6Type::Long, 3);
    addConst("vbDataActionMoveLast", Vb6Type::Long, 4);
    addConst("vbDataActionAddNew", Vb6Type::Long, 5);
    addConst("vbDataActionUpdate", Vb6Type::Long, 6);
    addConst("vbDataActionDelete", Vb6Type::Long, 7);
    addConst("vbDataActionFind", Vb6Type::Long, 8);
    addConst("vbDataActionBookmark", Vb6Type::Long, 9);
    addConst("vbDataActionClose", Vb6Type::Long, 10);
    addConst("vbDataActionUnload", Vb6Type::Long, 11);

    // ---- VBRUN.DataBOFconstants (2) ----
    addConst("vbMoveFirst", Vb6Type::Long, 0);
    addConst("vbBOF", Vb6Type::Long, 1);

    // ---- VBRUN.DataEOFConstants (3) ----
    addConst("vbMoveLast", Vb6Type::Long, 0);
    addConst("vbEOF", Vb6Type::Long, 1);
    addConst("vbAddNew", Vb6Type::Long, 2);

    // ---- VBRUN.RecordsetTypeConstants (3) ----
    addConst("vbRSTypeTable", Vb6Type::Long, 0);
    addConst("vbRSTypeDynaset", Vb6Type::Long, 1);
    addConst("vbRSTypeSnapShot", Vb6Type::Long, 2);

    // ---- VBRUN.DefaultCursorTypeConstants (3) ----
    addConst("vbUseDefaultCursor", Vb6Type::Long, 0);
    addConst("vbUseODBCCursor", Vb6Type::Long, 1);
    addConst("vbUseServersideCursor", Vb6Type::Long, 2);

    // ---- VBRUN.VariantTypeConstants (9) ----
    addConst("vbVEmpty", Vb6Type::Long, 0);
    addConst("vbVNull", Vb6Type::Long, 1);
    addConst("vbVInteger", Vb6Type::Long, 2);
    addConst("vbVLong", Vb6Type::Long, 3);
    addConst("vbVSingle", Vb6Type::Long, 4);
    addConst("vbVDouble", Vb6Type::Long, 5);
    addConst("vbVCurrency", Vb6Type::Long, 6);
    addConst("vbVDate", Vb6Type::Long, 7);
    addConst("vbVString", Vb6Type::Long, 8);

    // ---- VBRUN.LinkErrorConstants (4) ----
    addConst("vbWrongFormat", Vb6Type::Long, 1);
    addConst("vbDDESourceClosed", Vb6Type::Long, 6);
    addConst("vbTooManyLinks", Vb6Type::Long, 7);
    addConst("vbDataTransferFailed", Vb6Type::Long, 8);

    // ---- VBRUN.LinkModeConstants (5) ----
    addConst("vbLinkNone", Vb6Type::Long, 0);
    addConst("vbLinkSource", Vb6Type::Long, 1);
    addConst("vbLinkAutomatic", Vb6Type::Long, 1);
    addConst("vbLinkManual", Vb6Type::Long, 2);
    addConst("vbLinkNotify", Vb6Type::Long, 3);

    // ---- VBRUN.OldLinkModeConstants (3) ----
    addConst("vbHot", Vb6Type::Long, 1);
    addConst("vbServer", Vb6Type::Long, 1);
    addConst("vbCold", Vb6Type::Long, 2);

    // ---- VBRUN.ClipBoardConstants (1) ----
    addConst("vbCFLink", Vb6Type::Long, -16640);

    // ---- VBRUN.DragConstants (2) ----
    addConst("vbBeginDrag", Vb6Type::Long, 1);
    addConst("vbEndDrag", Vb6Type::Long, 2);

    // ---- VBRUN.DragModeConstants (2) ----
    addConst("vbManual", Vb6Type::Long, 0);
    addConst("vbAutomatic", Vb6Type::Long, 1);

    // ---- VBRUN.FormArrangeConstants (4) ----
    addConst("vbCascade", Vb6Type::Long, 0);
    addConst("vbTileHorizontal", Vb6Type::Long, 1);
    addConst("vbTileVertical", Vb6Type::Long, 2);
    addConst("vbArrangeIcons", Vb6Type::Long, 3);

    // ---- VBRUN.MenuAccelConstants (75) ----
    addConst("vbMenuAccelCtrlA", Vb6Type::Long, 1);
    addConst("vbMenuAccelCtrlB", Vb6Type::Long, 2);
    addConst("vbMenuAccelCtrlC", Vb6Type::Long, 3);
    addConst("vbMenuAccelCtrlD", Vb6Type::Long, 4);
    addConst("vbMenuAccelCtrlE", Vb6Type::Long, 5);
    addConst("vbMenuAccelCtrlF", Vb6Type::Long, 6);
    addConst("vbMenuAccelCtrlG", Vb6Type::Long, 7);
    addConst("vbMenuAccelCtrlH", Vb6Type::Long, 8);
    addConst("vbMenuAccelCtrlI", Vb6Type::Long, 9);
    addConst("vbMenuAccelCtrlJ", Vb6Type::Long, 10);
    addConst("vbMenuAccelCtrlK", Vb6Type::Long, 11);
    addConst("vbMenuAccelCtrlL", Vb6Type::Long, 12);
    addConst("vbMenuAccelCtrlM", Vb6Type::Long, 13);
    addConst("vbMenuAccelCtrlN", Vb6Type::Long, 14);
    addConst("vbMenuAccelCtrlO", Vb6Type::Long, 15);
    addConst("vbMenuAccelCtrlP", Vb6Type::Long, 16);
    addConst("vbMenuAccelCtrlQ", Vb6Type::Long, 17);
    addConst("vbMenuAccelCtrlR", Vb6Type::Long, 18);
    addConst("vbMenuAccelCtrlS", Vb6Type::Long, 19);
    addConst("vbMenuAccelCtrlT", Vb6Type::Long, 20);
    addConst("vbMenuAccelCtrlU", Vb6Type::Long, 21);
    addConst("vbMenuAccelCtrlV", Vb6Type::Long, 22);
    addConst("vbMenuAccelCtrlW", Vb6Type::Long, 23);
    addConst("vbMenuAccelCtrlX", Vb6Type::Long, 24);
    addConst("vbMenuAccelCtrlY", Vb6Type::Long, 25);
    addConst("vbMenuAccelCtrlZ", Vb6Type::Long, 26);
    addConst("vbMenuAccelF1", Vb6Type::Long, 27);
    addConst("vbMenuAccelF2", Vb6Type::Long, 28);
    addConst("vbMenuAccelF3", Vb6Type::Long, 29);
    addConst("vbMenuAccelF4", Vb6Type::Long, 30);
    addConst("vbMenuAccelF5", Vb6Type::Long, 31);
    addConst("vbMenuAccelF6", Vb6Type::Long, 32);
    addConst("vbMenuAccelF7", Vb6Type::Long, 33);
    addConst("vbMenuAccelF8", Vb6Type::Long, 34);
    addConst("vbMenuAccelF9", Vb6Type::Long, 35);
    addConst("vbMenuAccelF11", Vb6Type::Long, 36);
    addConst("vbMenuAccelF12", Vb6Type::Long, 37);
    addConst("vbMenuAccelCtrlF1", Vb6Type::Long, 38);
    addConst("vbMenuAccelCtrlF2", Vb6Type::Long, 39);
    addConst("vbMenuAccelCtrlF3", Vb6Type::Long, 40);
    addConst("vbMenuAccelCtrlF4", Vb6Type::Long, 41);
    addConst("vbMenuAccelCtrlF5", Vb6Type::Long, 42);
    addConst("vbMenuAccelCtrlF6", Vb6Type::Long, 43);
    addConst("vbMenuAccelCtrlF7", Vb6Type::Long, 44);
    addConst("vbMenuAccelCtrlF8", Vb6Type::Long, 45);
    addConst("vbMenuAccelCtrlF9", Vb6Type::Long, 46);
    addConst("vbMenuAccelCtrlF11", Vb6Type::Long, 47);
    addConst("vbMenuAccelCtrlF12", Vb6Type::Long, 48);
    addConst("vbMenuAccelShiftF1", Vb6Type::Long, 49);
    addConst("vbMenuAccelShfitF2", Vb6Type::Long, 50);
    addConst("vbMenuAccelShiftF3", Vb6Type::Long, 51);
    addConst("vbMenuAccelShiftF4", Vb6Type::Long, 52);
    addConst("vbMenuAccelShiftF5", Vb6Type::Long, 53);
    addConst("vbMenuAccelShiftF6", Vb6Type::Long, 54);
    addConst("vbMenuAccelShiftF7", Vb6Type::Long, 55);
    addConst("vbMenuAccelShiftF8", Vb6Type::Long, 56);
    addConst("vbMenuAccelShiftF9", Vb6Type::Long, 57);
    addConst("vbMenuAccelShiftF11", Vb6Type::Long, 58);
    addConst("vbMenuAccelShiftF12", Vb6Type::Long, 59);
    addConst("vbMenuAccelShiftCtrlF1", Vb6Type::Long, 60);
    addConst("vbMenuAccelShiftCtrlF2", Vb6Type::Long, 61);
    addConst("vbMenuAccelShiftCtrlF3", Vb6Type::Long, 62);
    addConst("vbMenuAccelShiftCtrlF4", Vb6Type::Long, 63);
    addConst("vbMenuAccelShiftCtrlF5", Vb6Type::Long, 64);
    addConst("vbMenuAccelShiftCtrlF6", Vb6Type::Long, 65);
    addConst("vbMenuAccelShiftCtrlF7", Vb6Type::Long, 66);
    addConst("vbMenuAccelShiftCtrlF8", Vb6Type::Long, 67);
    addConst("vbMenuAccelShiftCtrlF9", Vb6Type::Long, 68);
    addConst("vbMenuAccelShiftCtrlF11", Vb6Type::Long, 69);
    addConst("vbMenuAccelShiftCtrlF12", Vb6Type::Long, 70);
    addConst("vbMenuAccelCtrlIns", Vb6Type::Long, 71);
    addConst("vbMenuAccelShiftIns", Vb6Type::Long, 72);
    addConst("vbMenuAccelDel", Vb6Type::Long, 73);
    addConst("vbMenuAccelShiftDel", Vb6Type::Long, 74);
    addConst("vbMenuAccelAltBksp", Vb6Type::Long, 75);

    // ---- VBRUN.SystemColorConstants (1) ----
    addConst("vbMenuBar", Vb6Type::Long, -2147483644);

    // ---- VBRUN.FormBorderStyleConstants (1) ----
    addConst("vbFixedDouble", Vb6Type::Long, 3);

    // ---- VBRUN.DrawModeConstants (14) ----
    addConst("vbNotMergePen", Vb6Type::Long, 2);
    addConst("vbMaskNotPen", Vb6Type::Long, 3);
    addConst("vbNotCopyPen", Vb6Type::Long, 4);
    addConst("vbMaskPenNot", Vb6Type::Long, 5);
    addConst("vbInvert", Vb6Type::Long, 6);
    addConst("vbXorPen", Vb6Type::Long, 7);
    addConst("vbNotMaskPen", Vb6Type::Long, 8);
    addConst("vbMaskPen", Vb6Type::Long, 9);
    addConst("vbNotXorPen", Vb6Type::Long, 10);
    addConst("vbNop", Vb6Type::Long, 11);
    addConst("vbMergeNotPen", Vb6Type::Long, 12);
    addConst("vbCopyPen", Vb6Type::Long, 13);
    addConst("vbMergePenNot", Vb6Type::Long, 14);
    addConst("vbMergePen", Vb6Type::Long, 15);

    // ---- VBRUN.StartUpPositionConstants (4) ----
    addConst("vbStartUpManual", Vb6Type::Long, 0);
    addConst("vbStartUpOwner", Vb6Type::Long, 1);
    addConst("vbStartUpScreen", Vb6Type::Long, 2);
    addConst("vbStartUpWindowsDefault", Vb6Type::Long, 3);

    // ---- VBRUN.DrawStyleConstants (4) ----
    addConst("vbDash", Vb6Type::Long, 1);
    addConst("vbDashDot", Vb6Type::Long, 3);
    addConst("vbDashDotDot", Vb6Type::Long, 4);
    addConst("vbInsideSolid", Vb6Type::Long, 6);

    // ---- VBRUN.FillStyleConstants (6) ----
    addConst("vbHorizontalLine", Vb6Type::Long, 2);
    addConst("vbVerticalLine", Vb6Type::Long, 3);
    addConst("vbUpwardDiagonal", Vb6Type::Long, 4);
    addConst("vbDownwardDiagonal", Vb6Type::Long, 5);
    addConst("vbCross", Vb6Type::Long, 6);
    addConst("vbDiagonalCross", Vb6Type::Long, 7);

    // ---- VBRUN.OLEContainerConstants (34) ----
    addConst("vbOLELinked", Vb6Type::Long, 0);
    addConst("vbOLEEmbedded", Vb6Type::Long, 1);
    addConst("vbOLENone", Vb6Type::Long, 3);
    addConst("vbOLEEither", Vb6Type::Long, 2);
    addConst("vbOLEAutomatic", Vb6Type::Long, 0);
    addConst("vbOLEFrozen", Vb6Type::Long, 1);
    addConst("vbOLEManual", Vb6Type::Long, 2);
    addConst("vbOLEActivateManual", Vb6Type::Long, 0);
    addConst("vbOLEActivateGetFocus", Vb6Type::Long, 1);
    addConst("vbOLEActivateDoubleclick", Vb6Type::Long, 2);
    addConst("vbOLEActivateAuto", Vb6Type::Long, 3);
    addConst("vbOLESizeClip", Vb6Type::Long, 0);
    addConst("vbOLESizeStretch", Vb6Type::Long, 1);
    addConst("vbOLESizeAutoSize", Vb6Type::Long, 2);
    addConst("vbOLESizeZoom", Vb6Type::Long, 3);
    addConst("vbOLEDisplayContent", Vb6Type::Long, 0);
    addConst("vbOLEDisplayIcon", Vb6Type::Long, 1);
    addConst("vbOLEChanged", Vb6Type::Long, 0);
    addConst("vbOLESaved", Vb6Type::Long, 1);
    addConst("vbOLEClosed", Vb6Type::Long, 2);
    addConst("vbOLERenamed", Vb6Type::Long, 3);
    addConst("vbOLEPrimary", Vb6Type::Long, 0);
    addConst("vbOLEShow", Vb6Type::Long, -1);
    addConst("vbOLEOpen", Vb6Type::Long, -2);
    addConst("vbOLEHide", Vb6Type::Long, -3);
    addConst("vbOLEUIActivate", Vb6Type::Long, -4);
    addConst("vbOLEInPlaceActivate", Vb6Type::Long, -5);
    addConst("vbOLEDiscardUndoState", Vb6Type::Long, -6);
    addConst("vbOLEFlagGrayed", Vb6Type::Long, 1);
    addConst("vbOLEFlagDisabled", Vb6Type::Long, 2);
    addConst("vbOLEFlagChecked", Vb6Type::Long, 8);
    addConst("vbOLEFlagSeparator", Vb6Type::Long, 2048);
    addConst("vbOLEMiscFlagMemStorage", Vb6Type::Long, 1);
    addConst("vbOLEMiscFlagDisableInPlace", Vb6Type::Long, 2);

    // ---- VBRUN.MenuControlConstants (5) ----
    addConst("vbPopupMenuLeftAlign", Vb6Type::Long, 0);
    addConst("vbPopupMenuCenterAlign", Vb6Type::Long, 4);
    addConst("vbPopupMenuRightAlign", Vb6Type::Long, 8);
    addConst("vbPopupMenuLeftButton", Vb6Type::Long, 0);
    addConst("vbPopupMenuRightButton", Vb6Type::Long, 2);

    // ---- VBRUN.RasterOpConstants (7) ----
    addConst("vbDstInvert", Vb6Type::Long, 5570569);
    addConst("vbMergeCopy", Vb6Type::Long, 12583114);
    addConst("vbMergePaint", Vb6Type::Long, 12255782);
    addConst("vbNotSrcCopy", Vb6Type::Long, 3342344);
    addConst("vbNotSrcErase", Vb6Type::Long, 1114278);
    addConst("vbSrcErase", Vb6Type::Long, 4457256);
    addConst("vbPatPaint", Vb6Type::Long, 16452105);

    // ---- VBRUN.ListBoxConstants (2) ----
    addConst("vbListBoxStandard", Vb6Type::Long, 0);
    addConst("vbListBoxCheckbox", Vb6Type::Long, 1);

    // ---- VBRUN.LoadPictureSizeConstants (5) ----
    addConst("vbLPSmall", Vb6Type::Long, 0);
    addConst("vbLPLarge", Vb6Type::Long, 1);
    addConst("vbLPSmallShell", Vb6Type::Long, 2);
    addConst("vbLPLargeShell", Vb6Type::Long, 3);
    addConst("vbLPCustom", Vb6Type::Long, 4);

    // ---- VBRUN.LoadPictureColorConstants (4) ----
    addConst("vbLPDefault", Vb6Type::Long, 0);
    addConst("vbLPMonochrome", Vb6Type::Long, 1);
    addConst("vbLPVGAColor", Vb6Type::Long, 2);
    addConst("vbLPColor", Vb6Type::Long, 3);

    // ---- VBRUN.HitResultConstants (1) ----
    addConst("vbHitResultClose", Vb6Type::Long, 2);

    // ---- VBRUN.LogModeConstants (2) ----
    addConst("vbLogOverwrite", Vb6Type::Long, 16);
    addConst("vbLogThreadID", Vb6Type::Long, 32);
