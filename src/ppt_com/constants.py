"""PowerPoint and MSO COM Automation Constants.

Central repository of all enumeration constants used across the MCP server.
All constants are defined as module-level integers grouped by enumeration type.
"""

import os

# ==============================================================================
# MsoTriState
# ==============================================================================
msoTrue = -1
msoFalse = 0
msoCTrue = 1
msoTriStateToggle = -3
msoTriStateMixed = -2

# ==============================================================================
# PpWindowState
# ==============================================================================
ppWindowNormal = 1
ppWindowMinimized = 2
ppWindowMaximized = 3

# ==============================================================================
# PpViewType
# ==============================================================================
ppViewSlide = 1
ppViewSlideMaster = 2
ppViewNotesPage = 3
ppViewHandoutMaster = 4
ppViewNotesMaster = 5
ppViewOutline = 6
ppViewSlideSorter = 7
ppViewTitleMaster = 8
ppViewNormal = 9
ppViewPrintPreview = 10
ppViewThumbnails = 11
ppViewMasterThumbnails = 12

# ==============================================================================
# PpSlideLayout
# ==============================================================================
ppLayoutTitle = 1
ppLayoutText = 2
ppLayoutTwoColumnText = 3
ppLayoutTable = 4
ppLayoutTextAndChart = 5
ppLayoutChartAndText = 6
ppLayoutOrgchart = 7
ppLayoutChart = 8
ppLayoutTextAndClipArt = 9
ppLayoutClipArtAndText = 10
ppLayoutTitleOnly = 11
ppLayoutBlank = 12
ppLayoutTextAndObject = 13
ppLayoutObjectAndText = 14
ppLayoutLargeObject = 15
ppLayoutObject = 16
ppLayoutTextAndMediaClip = 17
ppLayoutMediaClipAndText = 18
ppLayoutObjectOverText = 19
ppLayoutTextOverObject = 20
ppLayoutTextAndTwoObjects = 21
ppLayoutTwoObjectsAndText = 22
ppLayoutTwoObjectsOverText = 23
ppLayoutFourObjects = 24
ppLayoutVerticalText = 25
ppLayoutClipArtAndVerticalText = 26
ppLayoutVerticalTitleAndText = 27
ppLayoutVerticalTitleAndTextOverChart = 28
ppLayoutTwoObjects = 29
ppLayoutObjectAndTwoObjects = 30
ppLayoutTwoObjectsAndObject = 31
ppLayoutCustom = 32
ppLayoutSectionHeader = 33
ppLayoutComparison = 34
ppLayoutContentWithCaption = 35
ppLayoutPictureWithCaption = 36
ppLayoutMixed = -2

# ==============================================================================
# PpSaveAsFileType
# ==============================================================================
ppSaveAsPresentation = 1
ppSaveAsTemplate = 5
ppSaveAsRTF = 6
ppSaveAsShow = 7
ppSaveAsAddIn = 8
ppSaveAsDefault = 11
ppSaveAsGIF = 16
ppSaveAsJPG = 17
ppSaveAsPNG = 18
ppSaveAsBMP = 19
ppSaveAsTIF = 21
ppSaveAsOpenXMLPresentation = 24
ppSaveAsOpenXMLPresentationMacroEnabled = 25
ppSaveAsOpenXMLTemplate = 26
ppSaveAsOpenXMLTemplateMacroEnabled = 27
ppSaveAsOpenXMLShow = 28
ppSaveAsOpenXMLShowMacroEnabled = 29
ppSaveAsOpenXMLAddin = 30
ppSaveAsOpenXMLTheme = 31
ppSaveAsPDF = 32
ppSaveAsXPS = 33
ppSaveAsOpenDocumentPresentation = 35
ppSaveAsWMV = 37
ppSaveAsMP4 = 39

# ==============================================================================
# MsoShapeType
# ==============================================================================
msoAutoShape = 1
msoCallout = 2
msoChart = 3
msoComment = 4
msoFreeform = 5
msoGroup = 6
msoEmbeddedOLEObject = 7
msoFormControl = 8
msoLine = 9
msoLinkedOLEObject = 10
msoLinkedPicture = 11
msoOLEControlObject = 12
msoPicture = 13
msoPlaceholder = 14
msoTextEffect = 15
msoMedia = 16
msoTextBox = 17
msoTable = 19
msoSmartArt = 24

# ==============================================================================
# MsoAutoShapeType (commonly used)
# ==============================================================================
msoShapeRectangle = 1
msoShapeParallelogram = 2
msoShapeTrapezoid = 3
msoShapeDiamond = 4
msoShapeRoundedRectangle = 5
msoShapeOctagon = 6
msoShapeIsoscelesTriangle = 7
msoShapeRightTriangle = 8
msoShapeOval = 9
msoShapeHexagon = 10
msoShapeCross = 11
msoShapeRegularPentagon = 12
msoShapeCan = 13
msoShapeCube = 14
msoShapeSmileyFace = 17
msoShapeDonut = 18
msoShapeNoSymbol = 19
msoShapeHeart = 21
msoShapeLightningBolt = 22
msoShapeSun = 23
msoShapeMoon = 24
msoShapeArc = 25
msoShapeRightArrow = 33
msoShapeLeftArrow = 34
msoShapeUpArrow = 35
msoShapeDownArrow = 36
msoShapeLeftRightArrow = 37
msoShapeUpDownArrow = 38
msoShapeQuadArrow = 39
msoShapePentagon = 51
msoShapeChevron = 52
msoShapeFlowchartProcess = 61
msoShapeFlowchartDecision = 63
msoShapeFlowchartData = 64
msoShapeFlowchartDocument = 67
msoShapeFlowchartTerminator = 69
msoShapeFlowchartConnector = 73
msoShapeExplosion1 = 89
msoShapeExplosion2 = 90
msoShape4pointStar = 91
msoShape5pointStar = 92
msoShape8pointStar = 93
msoShape16pointStar = 94
msoShape24pointStar = 95
msoShape32pointStar = 96
msoShapeCloud = 179

# ==============================================================================
# PpPlaceholderType
# ==============================================================================
ppPlaceholderMixed = -2
ppPlaceholderTitle = 1
ppPlaceholderBody = 2
ppPlaceholderCenterTitle = 3
ppPlaceholderSubtitle = 4
ppPlaceholderVerticalTitle = 5
ppPlaceholderVerticalBody = 6
ppPlaceholderObject = 7
ppPlaceholderChart = 8
ppPlaceholderBitmap = 9
ppPlaceholderMediaClip = 10
ppPlaceholderOrgChart = 11
ppPlaceholderTable = 12
ppPlaceholderSlideNumber = 13
ppPlaceholderHeader = 14
ppPlaceholderFooter = 15
ppPlaceholderDate = 16
ppPlaceholderVerticalObject = 17
ppPlaceholderPicture = 18

# ==============================================================================
# PpParagraphAlignment
# ==============================================================================
ppAlignLeft = 1
ppAlignCenter = 2
ppAlignRight = 3
ppAlignJustify = 4
ppAlignDistribute = 5

# ==============================================================================
# PpDirection (ParagraphFormat.TextDirection)
# ==============================================================================
ppDirectionLeftToRight = 1
ppDirectionRightToLeft = 2
ppDirectionMixed = -2

# ==============================================================================
# MsoTextOrientation
# ==============================================================================
msoTextOrientationHorizontal = 1
msoTextOrientationUpward = 2
msoTextOrientationDownward = 3
msoTextOrientationVerticalFarEast = 4
msoTextOrientationVertical = 5
msoTextOrientationHorizontalRotatedFarEast = 6

# ==============================================================================
# PpAutoSize
# ==============================================================================
ppAutoSizeNone = 0
ppAutoSizeShapeToFitText = 1
ppAutoSizeTextToFitShape = 2  # MsoAutoSize (TextFrame2 only) — shrink text on overflow
ppAutoSizeMixed = -2

# ==============================================================================
# MsoZOrderCmd
# ==============================================================================
msoBringToFront = 0
msoSendToBack = 1
msoBringForward = 2
msoSendBackward = 3

# ==============================================================================
# MsoFlipCmd
# ==============================================================================
msoFlipHorizontal = 0
msoFlipVertical = 1

# ==============================================================================
# MsoFillType
# ==============================================================================
msoFillSolid = 1
msoFillPatterned = 2
msoFillGradient = 3
msoFillTextured = 4
msoFillBackground = 5
msoFillPicture = 6

# ==============================================================================
# MsoGradientStyle
# ==============================================================================
msoGradientHorizontal = 1
msoGradientVertical = 2
msoGradientDiagonalUp = 3
msoGradientDiagonalDown = 4
msoGradientFromCorner = 5
msoGradientFromCenter = 7

# ==============================================================================
# MsoLineDashStyle
# ==============================================================================
msoLineSolid = 1
msoLineSquareDot = 2
msoLineRoundDot = 3
msoLineDash = 4
msoLineDashDot = 5
msoLineDashDotDot = 6
msoLineLongDash = 7
msoLineLongDashDot = 8
msoLineLongDashDotDot = 9
# 10 to 12 are OOXML's sysDash, sysDot and sysDashDot. The enum page stops at
# 9, but COM accepts these and reads them back unchanged, and a line styled by
# hand in the PowerPoint UI often carries one.
msoLineSysDash = 10
msoLineSysDot = 11
msoLineSysDashDot = 12

# The dash style names every line tool accepts (ppt_set_line,
# ppt_format_connector, ppt_set_table_borders), and the names
# ppt_get_shape_info reports a line's dash style in.
DASH_STYLE_MAP = {
    "solid": msoLineSolid,
    "square_dot": msoLineSquareDot,
    "round_dot": msoLineRoundDot,
    "dash": msoLineDash,
    "dash_dot": msoLineDashDot,
    "dash_dot_dot": msoLineDashDotDot,
    "long_dash": msoLineLongDash,
    "long_dash_dot": msoLineLongDashDot,
    "long_dash_dot_dot": msoLineLongDashDotDot,
    "sys_dash": msoLineSysDash,
    "sys_dot": msoLineSysDot,
    "sys_dash_dot": msoLineSysDashDot,
}
DASH_STYLE_NAMES = {v: k for k, v in DASH_STYLE_MAP.items()}

# Older names that still work. ppt_set_table_borders took 'dot', which sent 3,
# and 3 is msoLineRoundDot, so 'dot' keeps drawing round dots.
DASH_STYLE_ALIASES = {
    "dot": msoLineRoundDot,
}

DASH_STYLE_DESCRIPTION = (
    "Dash style: 'solid', 'square_dot', 'round_dot', 'dash', 'dash_dot', "
    "'dash_dot_dot', 'long_dash', 'long_dash_dot', 'long_dash_dot_dot', "
    "'sys_dash', 'sys_dot', or 'sys_dash_dot'"
)


def dash_style_value(name):
    """The MsoLineDashStyle number for a dash style name.

    Case and surrounding space are ignored and the older aliases are accepted.
    An unknown name raises ValueError listing the valid ones.
    """
    key = str(name).strip().lower()
    value = DASH_STYLE_MAP.get(key, DASH_STYLE_ALIASES.get(key))
    if value is None:
        raise ValueError(
            f"Unknown dash_style '{name}'. "
            f"Valid values: {list(DASH_STYLE_MAP.keys())}"
        )
    return value


def check_dash_style(name):
    """Field validator body for a dash_style input: normalise it or reject it."""
    if name is None:
        return None
    dash_style_value(name)
    return str(name).strip().lower()

# ==============================================================================
# MsoArrowheadStyle
# ==============================================================================
msoArrowheadNone = 1
msoArrowheadTriangle = 2
msoArrowheadOpen = 3
msoArrowheadStealth = 4
msoArrowheadDiamond = 5
msoArrowheadOval = 6

# ==============================================================================
# MsoThemeColorIndex
# ==============================================================================
msoThemeColorDark1 = 1
msoThemeColorLight1 = 2
msoThemeColorDark2 = 3
msoThemeColorLight2 = 4
msoThemeColorAccent1 = 5
msoThemeColorAccent2 = 6
msoThemeColorAccent3 = 7
msoThemeColorAccent4 = 8
msoThemeColorAccent5 = 9
msoThemeColorAccent6 = 10
msoThemeColorHyperlink = 11
msoThemeColorFollowedHyperlink = 12

# ==============================================================================
# PpBulletType
# ==============================================================================
ppBulletNone = 0
ppBulletUnnumbered = 1
ppBulletNumbered = 2
ppBulletPicture = 3

# ==============================================================================
# PpNumberedBulletStyle (subset commonly used outside CJK/Hindi/Hebrew/Thai)
# ==============================================================================
ppBulletAlphaLCPeriod = 0
ppBulletAlphaUCPeriod = 1
ppBulletArabicParenRight = 2
ppBulletArabicPeriod = 3
ppBulletRomanLCParenBoth = 4
ppBulletRomanLCParenRight = 5
ppBulletRomanLCPeriod = 6
ppBulletRomanUCPeriod = 7
ppBulletAlphaLCParenBoth = 8
ppBulletAlphaLCParenRight = 9
ppBulletAlphaUCParenBoth = 10
ppBulletAlphaUCParenRight = 11
ppBulletArabicParenBoth = 12
ppBulletArabicPlain = 13
ppBulletRomanUCParenBoth = 14
ppBulletRomanUCParenRight = 15
ppBulletKanjiKoreanPlain = 26
ppBulletKanjiKoreanPeriod = 27
ppBulletArabicDBPlain = 28
ppBulletArabicDBPeriod = 29

# ==============================================================================
# PpSelectionType
# ==============================================================================
ppSelectionNone = 0
ppSelectionSlides = 1
ppSelectionShapes = 2
ppSelectionText = 3

# ==============================================================================
# PpSlideShowState
# ==============================================================================
ppSlideShowRunning = 1
ppSlideShowPaused = 2
ppSlideShowBlackScreen = 3
ppSlideShowWhiteScreen = 4
ppSlideShowDone = 5

# ==============================================================================
# PpSlideShowType
# ==============================================================================
ppShowTypeSpeaker = 1
ppShowTypeWindow = 2
ppShowTypeKiosk = 3

# ==============================================================================
# PpSlideShowAdvanceMode
# ==============================================================================
ppSlideShowManualAdvance = 1
ppSlideShowUseSlideTimings = 2

# ==============================================================================
# PpSlideShowRangeType
# ==============================================================================
ppShowAll = 1
ppShowSlideRange = 2
ppShowNamedSlideShow = 3

# ==============================================================================
# PpFixedFormatType
# ==============================================================================
ppFixedFormatTypePDF = 2
ppFixedFormatTypeXPS = 1

# ==============================================================================
# Shape type name mapping for human-readable output
# ==============================================================================
SHAPE_TYPE_NAMES = {
    1: "AutoShape",
    2: "Callout",
    3: "Chart",
    4: "Comment",
    5: "Freeform",
    6: "Group",
    7: "EmbeddedOLEObject",
    8: "FormControl",
    9: "Line",
    10: "LinkedOLEObject",
    11: "LinkedPicture",
    12: "OLEControlObject",
    13: "Picture",
    14: "Placeholder",
    15: "TextEffect",
    16: "Media",
    17: "TextBox",
    19: "Table",
    24: "SmartArt",
}

PLACEHOLDER_TYPE_NAMES = {
    1: "Title",
    2: "Body",
    3: "CenterTitle",
    4: "Subtitle",
    5: "VerticalTitle",
    6: "VerticalBody",
    7: "Object",
    8: "Chart",
    9: "Bitmap",
    10: "MediaClip",
    11: "OrgChart",
    12: "Table",
    13: "SlideNumber",
    14: "Header",
    15: "Footer",
    16: "Date",
    17: "VerticalObject",
    18: "Picture",
}

WINDOW_STATE_NAMES = {
    1: "normal",
    2: "minimized",
    3: "maximized",
}

SLIDESHOW_STATE_NAMES = {
    1: "running",
    2: "paused",
    3: "black_screen",
    4: "white_screen",
    5: "done",
}

SHOW_TYPE_NAMES = {
    1: "speaker",
    2: "window",
    3: "kiosk",
}

# ==============================================================================
# MsoConnectorType
# ==============================================================================
msoConnectorStraight = 1
msoConnectorElbow = 2
msoConnectorCurve = 3

# ==============================================================================
# PpActionType
# ==============================================================================
ppActionNone = 0
ppActionNextSlide = 1
ppActionPreviousSlide = 2
ppActionFirstSlide = 3
ppActionLastSlide = 4
ppActionEndShow = 6
ppActionHyperlink = 7

# ==============================================================================
# PpMouseActivation
# ==============================================================================
ppMouseClick = 1
ppMouseOver = 2

# ==============================================================================
# XlChartType (commonly used)
# ==============================================================================
xlArea = 1
xlLine = 4
xlPie = 5
xlBubble = 15
xlColumnClustered = 51
xlColumnStacked = 52
xlColumnStacked100 = 53
xl3DColumnClustered = 54
xlBarClustered = 57
xlBarStacked = 58
xlLineStacked = 63
xlLineMarkers = 65
xlPieExploded = 69
xlXYScatterLines = 74
xlAreaStacked = 76
xlStockHLC = 88
xlXYScatter = -4169
xlDoughnut = -4120
xl3DPie = -4102
xl3DLine = -4101
xlRadar = -4151

# ==============================================================================
# XlAxisType
# ==============================================================================
xlCategory = 1
xlValue = 2
xlSeriesAxis = 3

# ==============================================================================
# XlLegendPosition
# ==============================================================================
xlLegendPositionBottom = -4107
xlLegendPositionLeft = -4131
xlLegendPositionRight = -4152
xlLegendPositionTop = -4160
xlLegendPositionCorner = 2

# ==============================================================================
# MsoAnimEffect (commonly used)
# ==============================================================================
msoAnimEffectAppear = 1
msoAnimEffectFly = 2
msoAnimEffectBlinds = 3
msoAnimEffectBox = 4
msoAnimEffectCheckerboard = 5
msoAnimEffectCircle = 6
msoAnimEffectDiamond = 8
msoAnimEffectDissolve = 9
msoAnimEffectFade = 10
msoAnimEffectSplit = 16
msoAnimEffectWipe = 22
msoAnimEffectZoom = 23
msoAnimEffectBounce = 26
msoAnimEffectFloat = 30
msoAnimEffectGrowAndTurn = 31
msoAnimEffectSpin = 61
msoAnimEffectTransparency = 62

# ==============================================================================
# MsoAnimTriggerType
# ==============================================================================
msoAnimTriggerNone = 0
msoAnimTriggerOnPageClick = 1
msoAnimTriggerWithPrevious = 2
msoAnimTriggerAfterPrevious = 3
msoAnimTriggerOnShapeClick = 4

# ==============================================================================
# PpEntryEffect (slide transitions)
# ==============================================================================
# PowerPoint's own numbers. Fade, push, wipe, split and reveal used to be
# 3844 to 3848 here, which PowerPoint for Windows takes as no transition (a
# cut), circle, diamond and comb.
ppEffectNone = 0
ppEffectCut = 257
ppEffectFade = 1793  # through black
ppEffectFadeSmoothly = 3849  # what PowerPoint calls Fade
ppEffectPushDown = 3852
ppEffectPushLeft = 3853
ppEffectPushRight = 3854
ppEffectPushUp = 3855
ppEffectWipeLeft = 2817
ppEffectWipeUp = 2818
ppEffectWipeRight = 2819
ppEffectWipeDown = 2820
ppEffectSplitHorizontalOut = 3585
ppEffectSplitHorizontalIn = 3586
ppEffectSplitVerticalOut = 3587
ppEffectSplitVerticalIn = 3588
ppEffectRevealSmoothLeft = 3894
ppEffectRevealSmoothRight = 3895
ppEffectRevealBlackLeft = 3896
ppEffectRevealBlackRight = 3897
ppEffectRandom = 513
ppEffectBlindsHorizontal = 769
ppEffectBlindsVertical = 770
ppEffectDissolve = 1537

# ==============================================================================
# PpTransitionSpeed
# ==============================================================================
ppTransitionSpeedSlow = 1
ppTransitionSpeedMedium = 2
ppTransitionSpeedFast = 3

# ==============================================================================
# PpMediaType
# ==============================================================================
ppMediaTypeMixed = -2
ppMediaTypeOther = 1
ppMediaTypeSound = 2
ppMediaTypeMovie = 3

# ==============================================================================
# PpDateTimeFormat (for HeadersFooters)
# ==============================================================================
ppDateTimeMdyy = 1
ppDateTimeddddMMMMddyyyy = 2
ppDateTimedMMMMyyyy = 3
ppDateTimeMMMMdyyyy = 4
ppDateTimedMMMyy = 5
ppDateTimeMMMMyy = 6
ppDateTimeMMyy = 7
ppDateTimeMMddyyHmm = 8
ppDateTimeMMddyyhmmAMPM = 9
ppDateTimeHmm = 10
ppDateTimeHmmss = 11
ppDateTimehmmAMPM = 12
ppDateTimehmmssAMPM = 13

# ==============================================================================
# Name lookup maps for Phase 3
# ==============================================================================
CONNECTOR_TYPE_NAMES = {
    1: "straight",
    2: "elbow",
    3: "curve",
}

ANIMATION_EFFECT_NAMES = {
    # Entrance effects (1-53)
    1: "appear", 2: "fly", 3: "blinds", 4: "box",
    5: "checkerboard", 6: "circle", 8: "diamond",
    9: "dissolve", 10: "fade", 16: "split", 22: "wipe",
    23: "zoom", 26: "bounce", 30: "float", 31: "grow_and_turn",
    # Emphasis effects (54-82)
    54: "change_fill_color", 55: "change_font", 56: "change_font_color",
    57: "change_font_size", 59: "grow_shrink", 61: "spin", 62: "transparency",
    63: "bold_flash", 69: "color_wave", 73: "darken", 74: "desaturate",
    75: "flash_bulb", 78: "lighten", 80: "teeter", 82: "wave",
    # Motion path effects (86-149)
    86: "path_circle", 88: "path_diamond", 90: "path_star",
    92: "path_square", 94: "path_heart", 109: "path_loop",
    120: "path_left", 122: "path_arc_down", 123: "path_zigzag",
    125: "path_sine_wave", 126: "path_bounce_left", 127: "path_down",
    129: "path_arc_up", 131: "path_spiral_right", 132: "path_wave",
    134: "path_diagonal_down_right", 136: "path_arc_left",
    137: "path_funnel", 138: "path_spring", 139: "path_bounce_right",
    141: "path_diagonal_up_right", 143: "path_arc_right",
    148: "path_up", 149: "path_right",
}

ANIMATION_TRIGGER_NAMES = {
    0: "none", 1: "on_click", 2: "with_previous",
    3: "after_previous", 4: "on_shape_click",
}

# MsoAnimDirection
ANIM_DIRECTION_MAP = {
    "none": 0, "up": 1, "right": 2, "down": 3, "left": 4,
    "up_left": 6, "up_right": 7, "down_right": 8, "down_left": 9,
    "top": 10, "bottom": 11, "top_left": 12, "top_right": 13,
    "bottom_right": 14, "bottom_left": 15,
    "horizontal": 16, "vertical": 17, "across": 18,
    "in": 19, "out": 20,
    "clockwise": 21, "counterclockwise": 22,
    "horizontal_in": 23, "horizontal_out": 24,
    "vertical_in": 25, "vertical_out": 26,
}

ANIM_DIRECTION_NAMES = {v: k for k, v in ANIM_DIRECTION_MAP.items()}

# ==============================================================================
# Phase 4 Constants
# ==============================================================================

# MsoAlignCmd
msoAlignLefts = 0
msoAlignCenters = 1
msoAlignRights = 2
msoAlignTops = 3
msoAlignMiddles = 4
msoAlignBottoms = 5

# MsoDistributeCmd
msoDistributeHorizontally = 0
msoDistributeVertically = 1

# MsoFlipCmd
msoFlipHorizontal = 0
msoFlipVertical = 1

# MsoMergeCmd
msoMergeUnion = 1
msoMergeCombine = 2
msoMergeIntersect = 3
msoMergeSubtract = 4
msoMergeFragment = 5

# PpSlideSizeType
ppSlideSizeOnScreen = 1
ppSlideSizeLetterPaper = 2
ppSlideSizeA4Paper = 3
ppSlideSize35MM = 4
ppSlideSizeOverhead = 5
ppSlideSizeBanner = 6
ppSlideSizeCustom = 7
ppSlideSizeLedgerPaper = 8
ppSlideSizeA3Paper = 9
ppSlideSizeB4ISOPaper = 10
ppSlideSizeB5ISOPaper = 11
ppSlideSizeB4JISPaper = 12
ppSlideSizeB5JISPaper = 13
ppSlideSizeHagakiCard = 14
ppSlideSizeOnScreen16x9 = 15
ppSlideSizeOnScreen16x10 = 16

# MsoOrientation
msoOrientationHorizontal = 1
msoOrientationVertical = 2
msoOrientationMixed = -2

# PpSelectionType
ppSelectionNone = 0
ppSelectionSlides = 1
ppSelectionShapes = 2
ppSelectionText = 3

# PpPasteDataType
ppPasteDefault = 0
ppPasteBitmap = 1
ppPasteEnhancedMetafile = 2
ppPasteMetafilePicture = 3
ppPasteGIF = 4
ppPasteJPG = 5
ppPastePNG = 6
ppPasteText = 7
ppPasteHTML = 8
ppPasteRTF = 9
ppPasteOLEObject = 10
ppPasteShape = 11

# PpShapeFormatType (for Shape.Export)
ppShapeFormatGIF = 0
ppShapeFormatJPG = 1
ppShapeFormatPNG = 2
ppShapeFormatBMP = 3
ppShapeFormatWMF = 4
ppShapeFormatEMF = 5

# MsoGradientStyle (for backgrounds)
msoGradientHorizontal = 1
msoGradientVertical = 2
msoGradientDiagonalUp = 3
msoGradientDiagonalDown = 4
msoGradientFromCorner = 5
msoGradientFromTitle = 6
msoGradientFromCenter = 7

# Friendly name maps for Phase 4
ALIGN_CMD_MAP = {
    "left": 0, "center": 1, "right": 2,
    "top": 3, "middle": 4, "bottom": 5,
}

DISTRIBUTE_CMD_MAP = {
    "horizontal": 0, "vertical": 1,
}

FLIP_CMD_MAP = {
    "horizontal": 0, "vertical": 1,
}

MERGE_CMD_MAP = {
    "union": 1, "combine": 2, "intersect": 3,
    "subtract": 4, "fragment": 5,
}

SLIDE_SIZE_MAP = {
    "4:3": 1, "letter": 2, "a4": 3, "35mm": 4,
    "overhead": 5, "banner": 6, "custom": 7,
    "a3": 9, "16:9": 15, "16:10": 16, "widescreen": 15,
}

GRADIENT_STYLE_MAP = {
    "horizontal": 1, "vertical": 2,
    "diagonal_up": 3, "diagonal_down": 4,
    "from_corner": 5, "from_title": 6, "from_center": 7,
}

SHAPE_FORMAT_MAP = {
    "gif": 0, "jpg": 1, "png": 2, "bmp": 3,
    "wmf": 4, "emf": 5,
}

VIEW_TYPE_MAP = {
    "normal": 1, "slide_master": 2, "notes_page": 3,
    "handout_master": 4, "notes_master": 5,
    "outline": 6, "slide_sorter": 7,
    "title_master": 8, "reading": 10,
}

VIEW_TYPE_NAMES = {v: k for k, v in VIEW_TYPE_MAP.items()}

# ==============================================================================
# PpBorderType
# ==============================================================================
ppBorderTop          = 1
ppBorderLeft         = 2
ppBorderBottom       = 3
ppBorderRight        = 4
ppBorderDiagonalDown = 5
ppBorderDiagonalUp   = 6

# ==============================================================================
# MsoVerticalAnchor
# ==============================================================================
msoAnchorTop            = 1
msoAnchorTopBaseline    = 2
msoAnchorMiddle         = 3
msoAnchorBottom         = 4
msoAnchorBottomBaseLine = 5

# PpBaselineAlignment: where characters of different sizes in one line sit.
# Japanese text defaults to its own alignment, which centres an enlarged
# digit on the line instead of standing it on the baseline.
ppBaselineAlignBaseline = 1
msoVerticalAnchorMixed  = -2

# ==============================================================================
# MsoEditingType (for FreeformBuilder / ShapeNodes)
# ==============================================================================
msoEditingAuto      = 0  # Auto-select type based on connected segments
msoEditingCorner    = 1  # Sharp corner (independent control handles)
msoEditingSmooth    = 2  # Smooth curve (collinear handles, asymmetric lengths)
msoEditingSymmetric = 3  # Symmetric curve (collinear handles, equal lengths)

# ==============================================================================
# MsoSegmentType (for FreeformBuilder / ShapeNodes)
# ==============================================================================
msoSegmentLine  = 0  # Straight line segment
msoSegmentCurve = 1  # Bézier curve segment

# Lookup maps for freeform tools
EDITING_TYPE_MAP = {
    "auto": 0, "corner": 1, "smooth": 2, "symmetric": 3,
}
EDITING_TYPE_NAMES = {
    0: "auto", 1: "corner", 2: "smooth", 3: "symmetric",
}
SEGMENT_TYPE_MAP = {
    "line": 0, "curve": 1,
}
SEGMENT_TYPE_NAMES = {
    0: "line", 1: "curve",
}

# ==============================================================================
# MsoPictureColorType
# ==============================================================================
msoPictureAutomatic = 1
msoPictureGrayscale = 2
msoPictureBlackAndWhite = 3
msoPictureWatermark = 4

PICTURE_COLOR_TYPE_MAP = {
    "automatic": 1,
    "grayscale": 2,
    "black_and_white": 3,
    "watermark": 4,
}

PICTURE_COLOR_TYPE_NAMES = {v: k for k, v in PICTURE_COLOR_TYPE_MAP.items()}

# ==============================================================================
# MsoAnimAfterEffect
# ==============================================================================
msoAnimAfterEffectNone = 0
msoAnimAfterEffectDim = 1
msoAnimAfterEffectHide = 2
msoAnimAfterEffectHideOnNextClick = 3

AFTER_EFFECT_MAP = {
    "none": 0, "dim": 1, "hide": 2, "hide_on_next_click": 3,
}

AFTER_EFFECT_NAMES = {v: k for k, v in AFTER_EFFECT_MAP.items()}

# ==============================================================================
# MsoAnimateByLevel (text build level)
# ==============================================================================
msoAnimateLevelNone = 0
msoAnimateTextByAllLevels = 1
msoAnimateTextByFirstLevel = 2
msoAnimateTextBySecondLevel = 3
msoAnimateTextByThirdLevel = 4
msoAnimateTextByFourthLevel = 5
msoAnimateTextByFifthLevel = 6

BUILD_LEVEL_MAP = {
    "none": 0, "all_levels": 1, "first_level": 2, "second_level": 3,
    "third_level": 4, "fourth_level": 5, "fifth_level": 6,
}
BUILD_LEVEL_NAMES = {v: k for k, v in BUILD_LEVEL_MAP.items()}

# ==============================================================================
# MsoAnimTextUnitEffect
# ==============================================================================
msoAnimTextUnitEffectByParagraph = 0
msoAnimTextUnitEffectByCharacter = 1
msoAnimTextUnitEffectByWord = 2

TEXT_UNIT_EFFECT_MAP = {
    "by_paragraph": 0, "by_character": 1, "by_word": 2,
}
TEXT_UNIT_EFFECT_NAMES = {v: k for k, v in TEXT_UNIT_EFFECT_MAP.items()}

# The icon set ppt_add_svg_icon downloads from, and the set ppt_search_icons
# checks its matches against. Pinned, so a name that searched clean stays
# insertable. PPT_ICON_BASE_URL points it at a mirror with the same layout,
# such as unpkg, or at a local copy of the package as a file:// address.
ICON_PACKAGE_BASE = os.getenv(
    "PPT_ICON_BASE_URL", "https://cdn.jsdelivr.net/npm/@material-symbols/svg-400@0.31.3"
).rstrip("/")

# The names and keywords ppt_search_icons searches. PPT_ICON_METADATA_URL
# points it at a saved copy, as a file:// address, for a network that blocks
# Google Fonts.
ICON_METADATA_URL = os.getenv(
    "PPT_ICON_METADATA_URL", "https://fonts.google.com/metadata/icons"
)
