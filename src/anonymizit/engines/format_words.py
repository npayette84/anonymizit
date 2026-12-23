"""The words that Word and PowerPoint files use as values, like wrap="square". None of them is a name, also when a name reads the same.

They come from the published schemas of the format (ECMA-376 and what Microsoft added later), and from values that Office writes where the schemas allow any text.
"""

FORMAT_WORDS = frozenset(
    """
    above absolute accent1 accent2 accent3 accent4 accent5 accent6 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 accentCallout1 accentCallout2 accentCallout3
    actionButtonBackPrevious actionButtonBeginning actionButtonBlank actionButtonDocument actionButtonEnd actionButtonForwardNext actionButtonHelp actionButtonHome
    actionButtonInformation actionButtonMovie actionButtonReturn actionButtonSound activeBorder activeCaption addressBook administrators aft after afterEffect afterGroup
    airplane aiueo aiueoFullWidth aliceBlue align alignOff alignTx all allAtOnce allLines allPages allPts alongPath alphaLcParenBoth alphaLcParenR alphaLcPeriod
    alphaUcParenBoth alphaUcParenR alphaUcPeriod always ancst ancstOrSelf angle animLvl animOne antiqueWhite antsBlack antsRed any appWorkspace apples aqua aquamarine ar
    arabic1Minus arabic2Minus arabicAbjad arabicAlpha arabicDbPeriod arabicDbPlain arabicParenBoth arabicParenR arabicPeriod arabicPlain arc archedScallops area around arr
    arrow artDeco asst atLeast atMost auto autoExp autoText autoTxRot autoTxt autoZero autofit azure b bCtr bCtrCh bCtrDes bL bMarg bOff bR babyPacifier babyRattle back
    background background1 background2 backwardCompatible bahtText bal balanced balloons3Colors balloonsHotAir band1Horz band1Vert band2Horz band2Vert banner bar barn base
    basedOn baseline basicBlackDashes basicBlackDots basicBlackSquares basicThinLines basicWhiteDashes basicWhiteDots basicWhiteSquares basicWideInline basicWideMidline
    basicWideOutline bats bbPlcHdr bef before beg begMarg begPad begPts begSty begin beige below bend bendDist bendPt beneathText bentArrow bentConnector2 bentConnector3
    bentConnector4 bentConnector5 bentUpArrow bestFit between bevel bg bg1 bg2 bi bib billions bin birds birdsFlight bisque bkPtFixedVal bkpt bl black blackGray
    blackTextAndLines blackTextOnWhite blackWhite blanchedAlmond blank blinds blinkBackground block blockArc blue blueViolet bmp body bold bool borderCallout1 borderCallout2
    borderCallout3 bot both bothSides bottom bottomMargin boundingBox boundingCube box boxWhisker br bracePair bracketPair branch breadthByLvl breadthByNode brightRoom brown
    browser bstr btLr btnFace btnHighlight btnShadow btnText bulEnabled bullet bullseye burlyWood bw cabins cadetBlue cakeSlice calculated call callout callout1 callout2
    callout3 can canSlip candyCorn canvas caption captionText cardinalText catalog category categoryEl ccw ccwIn ccwOut celticKnotwork center centerGroup centered
    certificateBanner ch chAlign chDir chMax chPref chainLink champagneBottle char character chart chartAndTx chartPlus chartStar chartX chartreuse checkedBarBlack
    checkedBarColor checkerboard checkered chevron chicago childStyle chilly chineseCounting chineseCountingThousand chineseLegalSimplified chocolate chord chosung
    christmasTree circle circleNumDbPlain circleNumWdBlackPlain circleNumWdWhitePlain circlesLines circlesRectangles circularArrow classic classicalWave clean clear clickEffect
    clickPar clip clipArt clipArtAndTx clipArtAndVertTx clocks cloud cloudCallout clr clsid clustered clusteredColumn cnt col colon color cols column comma comments compass
    compatibilityMode composite compressPunctuation compressPunctuationAndJapaneseKana cone coneToMax confetti confettiGrays confettiOutline confettiStreamers confettiWhite
    conn connDist connRout connector cont contDir content contentLocked contextual contextualDiscretional contextualHistorical contextualHistoricalDiscretional
    continuationNotice continuationSeparator continue continuous contrasting contributors convex conveyor coolSlant coral corner cornerTabs cornerTriangles cornflowerBlue
    cornsilk couponCutoutDashes couponCutoutDots coverPg crazyMaze creaturesButterfly creaturesFish creaturesInsects creaturesLadyBug crimson cross crossStitch crush ctr
    ctrShpMap ctrTitle ctrX ctrXOff ctrY ctrYOff cube cup curly current currentDate currentTime curtains curve curved curvedConnector2 curvedConnector3 curvedConnector4
    curvedConnector5 curvedDownArrow curvedLeftArrow curvedRightArrow curvedUpArrow cust custAutoTxt custBib custCoverPg custEq custFtrs custHdrs custPgNum custPgNumB
    custPgNumMargins custPgNumT custQuickParts custTblOfContents custTbls custTxtBox custWatermarks custom custom1 custom2 custom3 custom4 custom5 cw cwIn cwOut cy cyan cycle
    cylinder d dark1 dark2 darkBlue darkCyan darkGoldenrod darkGray darkGreen darkGrey darkKhaki darkMagenta darkOliveGreen darkOrange darkOrchid darkRed darkSalmon
    darkSeaGreen darkSlateBlue darkSlateGray darkSlateGrey darkTurquoise darkViolet darkYellow darken darkenLess dash dashDnDiag dashDot dashDotDot dashDotDotHeavy dashDotHeavy
    dashDotStroked dashHeavy dashHorz dashLong dashLongHeavy dashSmallGap dashUpDiag dashVert dashed dashedHeavy dashedSmall database date dateTime datetimeFigureOut days
    dbColumn dbl dblStrike dec decagon decimal decimalEnclosedCircle decimalEnclosedCircleChinese decimalEnclosedFullstop decimalEnclosedParen decimalFullWidth
    decimalFullWidth2 decimalHalfWidth decimalZero decoArch decoArchColor decoBlocks decorative deepPink deepSkyBlue def default depth depthByBranch depthByNode des desOrSelf
    dgm diagBrick diagCross diagStripe diam diamond diamondsGray dim dimGray dimGrey dir dirty discrete discretional dissolve dist distribute distributeLetter distributeSpace
    divot dk1 dk2 dkBlue dkCyan dkDnDiag dkEdge dkGoldenrod dkGray dkGreen dkGrey dkHorz dkKhaki dkMagenta dkOliveGreen dkOrange dkOrchid dkRed dkSalmon dkSeaGreen dkSlateBlue
    dkSlateGray dkSlateGrey dkTurquoise dkUpDiag dkVert dkViolet dnDiag doNotCompress doNotFlipMirrorIndents doc docEnd docParts document1 document2 docx dodecagon dodgerBlue
    dollarText donut doors dot dotDash dotDashHeavy dotDmnd dotDotDash dotDotDashHeavy dotGrid dotted dottedHeavy double doubleD doubleDiamonds doubleWave down downArrow
    downArrowCallout drape drop dstNode dt dxa ea1ChsPeriod ea1ChsPlain ea1ChtPeriod ea1ChtPlain ea1JpnChsDbPeriod ea1JpnKorPeriod ea1JpnKorPlain eaVert eachPage eachSect
    earth1 earth2 earth3 eastAsia eclipsingSquares1 eclipsingSquares2 edge edit editors eggsBlack el elbow ellipse ellipseRibbon ellipseRibbon2 ellipsis emDash email emboss emf
    emph enDash enableOpenTypeFeatures end endCnv endMarg endPad endPts endSty entr envelopes eq equ error even evenPage everyone evt exact exclusive exit exp f fNode factor
    fade fallOver fallback false fans fast fax filetime filled film firebrick firecrackers first firstAndLastLine firstCol firstLineOnly firstPage firstRow fitToSlide fixed
    fixedVal flash flat flip flood floralWhite flowChartAlternateProcess flowChartCollate flowChartConnector flowChartDecision flowChartDelay flowChartDisplay flowChartDocument
    flowChartExtract flowChartInputOutput flowChartInternalStorage flowChartMagneticDisk flowChartMagneticDrum flowChartMagneticTape flowChartManualInput
    flowChartManualOperation flowChartMerge flowChartMultidocument flowChartOfflineStorage flowChartOffpageConnector flowChartOnlineStorage flowChartOr
    flowChartPredefinedProcess flowChartPreparation flowChartProcess flowChartPunchedCard flowChartPunchedTape flowChartSort flowChartSummingJunction flowChartTerminator
    flowDir flowersBlockPrint flowersDaisies flowersModern1 flowersModern2 flowersPansy flowersRedRose flowersRoses flowersTeacup flowersTiny flythrough fmla folHlink
    foldedCorner follow followSib followedHyperlink font footer forestGreen formFld formLetters forms fourObj fracture fraktur frame frameStyle1 frameStyle2 frameStyle3
    frameStyle4 frameStyle5 frameStyle6 frameStyle7 freeze freezing fromB fromL fromR fromT front ftr ftrs fuchsia full fullPage funnel gainsboro gallery ganada gap ge gear6
    gear9 gems ghostWhite gif gingerbreadMan glitter glow gold goldenrod grDir gradient gradientActiveCaption gradientCenter gradientInactiveCaption gradientRadial
    gradientUnscaled gramEnd gramStart grav gray grayOutline grayScale grayText grayWhite green greenYellow gregorian gregorianArabic gregorianMeFrench gregorianUs
    gregorianXlitEnglish gregorianXlitFrench grey gridLegend gt gte h hArH hOff hagakiCard hairline half halfFrame handmade1 handmade2 handoutView handouts1 handouts2 handouts3
    handouts4 handouts6 handouts9 hang hardEdge harsh hash hdr hdrs header heart heartBalloon heartGray hearts heavy hebrew hebrew1 hebrew2 hebrew2Minus heebieJeebies heptagon
    hex hexagon hidden hide hierAlign hierBranch hierChild hierRoot high highContrast highKashida highlight highlightText hijri hindiAlpha1Period hindiAlphaPeriod
    hindiConsonants hindiCounting hindiNumParenR hindiNumPeriod hindiNumbers hindiVowels historical historicalDiscretional hlink hold holly homePlate honeycomb honeydew
    horizontalScroll horz horzAlign horzBrick horzCross horzStripe hotLight hotPink houseFunky hqprint hsl hundredMillions hundredThousands hundreds hybridMultilevel hyperlink
    hyphen hypnotic i i1 i2 i4 i8 iceCreamCones icon ideographDigital ideographEnclosedCircle ideographLegalTraditional ideographTraditional ideographZodiac
    ideographZodiacTraditional ignore image img in inBase inByRing inEnd inactiveBorder inactiveCaption inactiveCaptionText inclusive indefinite indent indianRed indigo infoBk
    infoText inherit init inline inner inset inside insideMargin int interactiveSeq invGray inverseGray iroha irohaFullWidth irregularSeal1 irregularSeal2 isometricBottomDown
    isometricBottomUp isometricLeftDown isometricLeftUp isometricOffAxis1Left isometricOffAxis1Right isometricOffAxis1Top isometricOffAxis2Left isometricOffAxis2Right
    isometricOffAxis2Top isometricOffAxis3Bottom isometricOffAxis3Left isometricOffAxis3Right isometricOffAxis4Bottom isometricOffAxis4Left isometricOffAxis4Right
    isometricRightDown isometricRightUp isometricTopDown isometricTopUp italic ivory japan japaneseCounting japaneseDigitalTenThousand japaneseLegal jpeg jpg just justLow khaki
    korea koreanCounting koreanDigital koreanDigital2 koreanLegal l lB lCtrCh lCtrDes lMarg lOff lT landscape largest last lastClick lastCol lastLineOnly lastRow lavender
    lavenderBlush lawnGreen layout ld le ledger left leftArrow leftArrowCallout leftBrace leftBracket leftCircularArrow leftMargin leftRightArrow leftRightArrowCallout
    leftRightCircularArrow leftRightRibbon leftRightUpArrow leftUpArrow legacy legacyFlat1 legacyFlat2 legacyFlat3 legacyFlat4 legacyHarsh1 legacyHarsh2 legacyHarsh3
    legacyHarsh4 legacyMatte legacyMetal legacyNormal1 legacyNormal2 legacyNormal3 legacyNormal4 legacyObliqueBottom legacyObliqueBottomLeft legacyObliqueBottomRight
    legacyObliqueFront legacyObliqueLeft legacyObliqueRight legacyObliqueTop legacyObliqueTopLeft legacyObliqueTopRight legacyPerspectiveBottom legacyPerspectiveBottomLeft
    legacyPerspectiveBottomRight legacyPerspectiveFront legacyPerspectiveLeft legacyPerspectiveRight legacyPerspectiveTop legacyPerspectiveTopLeft legacyPerspectiveTopRight
    legacyPlastic legacyWireframe lemonChiffon letter lg lgCheck lgConfetti lgDash lgDashDot lgDashDotDot lgGrid light1 light2 lightBlue lightBulb lightCoral lightCyan
    lightGoldenrodYellow lightGray lightGrayscale lightGreen lightGrey lightPink lightSalmon lightSeaGreen lightSkyBlue lightSlateGray lightSlateGrey lightSteelBlue lightYellow
    lighten lightenLess lightning1 lightning2 lightningBolt lights lime limeGreen lin linDir line lineInv lineMarker linear linen lines linesAndChars lining lnSpAfChP
    lnSpAfParP lnSpCh lnSpPar locked log long longCurve low lowKashida lowerLetter lowerRoman lpstr lpwstr lr lrTb lrTbV lrV lt lt1 lt2 ltBlue ltCoral ltCyan ltDnDiag
    ltGoldenrodYellow ltGray ltGreen ltGrey ltHorz ltPink ltSalmon ltSeaGreen ltSkyBlue ltSlateGray ltSlateGrey ltSteelBlue ltUpDiag ltVert ltYellow lte ltr lu lvl lvlAtOnce
    lvlOne macro magenta mailingLabels mainSeq major majorAscii majorBidi majorEastAsia majorHAnsi mapPins mapleLeaf mapleMuffins margin marker maroon marquee marqueeToothed
    master masterPages match mathDivide mathEqual mathMinus mathMultiply mathNotEqual mathPlus matte max maxDepth maxMin maximized med medAquamarine medBlue medOrchid medPurple
    medSeaGreen medSlateBlue medSpringGreen medTurquoise medVioletRed media mediaAndTx mediacall medium mediumAquamarine mediumBlue mediumKashida mediumOrchid mediumPurple
    mediumSeaGreen mediumSlateBlue mediumSpringGreen mediumTurquoise mediumVioletRed menu menuBar menuHighlight menuText metal mid midCat midL midR middle middleDot
    midnightBlue millions min minMax minimized minor minorAscii minorBidi minorEastAsia minorHAnsi mintCream minus mistyRose miter moccasin modern mongolianVert monospace
    months moon moons morning morph mosaic movingAvg mult multilevel musicNotes name narHorz narVert narrow native navajoWhite navy neCell neq never newDocument newPage
    newSection next nextClick nextColumn nextPage nextTo nil noArr noBar noSmoking noStrike node nodeHorzAlign nodeVertAlign nonAsst nonIsoscelesTrapezoid nonNorm none norm
    normal northwest notBeside notFirstPage notchedRightArrow notes notesMasterView notesView nothing null num numTab number numberInDash numbering nwCell obj objAndTwoObj
    objAndTx objOnly objOverTx objTx obliqueBottom obliqueBottomLeft obliqueBottomRight obliqueLeft obliqueRight obliqueTop obliqueTopLeft obliqueTopRight octagon oddPage off
    oldLace oldStyle olive oliveDrab on onBegin onCall onClick onDblClick onEnd onMouseOut onMouseOver onNext onPrev onStopAudio one oneCell open openDmnd orange orangeRed
    orchid ordinal ordinalText orgChart orgchart origami orthographicFront out outByRing outEnd outer outline outlineView outset outside outsideMargin oval ovals over overflow
    overhead overlap overrideTableStyleFontSizeAndJustification owners p packages page pageBottom pageCurlDouble pageCurlSingle paleGoldenrod paleGreen paleTurquoise
    paleVioletRed palmsBlack palmsColor pan papayaWhip paperClips papyrus par parOf parTrans parTxLTRAlign parTxRTLAlign paragraph parallel parallelogram parent paretoLine
    partyFavor partyGlass path pattern pct pct10 pct12 pct15 pct20 pct25 pct30 pct35 pct37 pct40 pct45 pct5 pct50 pct55 pct60 pct62 pct65 pct70 pct75 pct80 pct85 pct87 pct90
    pct95 peachPuff peelOff pencils pentagon people peopleHats peopleWaving percent percentStacked percentage period perspective perspectiveAbove perspectiveAboveLeftFacing
    perspectiveAboveRightFacing perspectiveBelow perspectiveContrastingLeftFacing perspectiveContrastingRightFacing perspectiveFront perspectiveHeroicExtremeLeftFacing
    perspectiveHeroicExtremeRightFacing perspectiveHeroicLeftFacing perspectiveHeroicRightFacing perspectiveLeft perspectiveRelaxed perspectiveRelaxedModerately
    perspectiveRight peru pg pgNum pgNumB pgNumMargins pgNumT phClr pic picTx picture pie pieWedge pink pixelate placeholder plaid plaque plaqueTabs plastic plum plus png
    poinsettias poly portrait pos posEven posOdd postageStamp powder powderBlue power preced precedSib pres presOf presParOf presentationAccent presentationText preserve
    prestige prev primFontSz print printer priority prism proportional pt ptInCategory ptInSeries pumpkin1 purple pushPinNote1 pushPinNote2 pyra pyraAcctBkgdNode pyraAcctPos
    pyraAcctRatio pyraAcctTxMar pyraAcctTxNode pyraLvlNode pyramid pyramidToMax pyramids pyramidsAbove quadArrow quadArrowCallout quadrants quarter r r4 r8 rB rCtrCh rCtrDes
    rMarg rOff rT radial random randombar rd readOnly rect red regionMap regular rel relative relaxedInset rels remove repeat repl resizeHandles rest restart restored rev
    revDir revPos reveal reverseDiagStripe rgb ribbon ribbon2 riblet right rightArrow rightArrowCallout rightBrace rightBracket rightMargin rightVertical rings ripple rl rlV
    rnd roman romanLcParenBoth romanLcParenR romanLcPeriod romanUcParenBoth romanUcParenR romanUcPeriod root rosyBrown rotPath round round1Rect round2DiagRect round2SameRect
    roundRect row rows royalBlue rsaAES rsaFull rtShortDist rtTriangle rtl ru russianLower russianUpper saddleBrown safari saka salmon sameClick sameDir sandyBrown sawtooth
    sawtoothGray scaredCat screen screen16x10 screen16x9 screen4x3 script scrollBar sdtContentLocked sdtLocked seCell seaGreen seaShell seattle secChAlign secFontSz secHead
    secLinDir secSibSp sectEnd seek segments self separate separator series seriesEl shadowedSquares shape shapes1 shapes2 sharksTeeth shdw1 shdw10 shdw11 shdw12 shdw13 shdw14
    shdw15 shdw16 shdw17 shdw18 shdw19 shdw2 shdw20 shdw3 shdw4 shdw5 shdw6 shdw7 shdw8 shdw9 shimmer shingle shorebirdTracks short shpTxLTRAlignCh shpTxRTLAlignCh shred sib
    sibSp sibTrans sienna sigma silver single singleLevel skipTimed skw skyBlue skyrocket slateBlue slateGray slateGrey sldImg sldMasterView sldNum sldSorterView
    sldThumbnailView sldView slide slidenum slides slope slow sm smCheck smConfetti smGrid small smileyFace smooth smoothMarker snake snapToChars sng sngStrike snip1Rect
    snip2DiagRect snip2SameRect snipRoundRect snow snowflakeFancy snowflakes soft softEdge softRound softmetal solid solidDmnd sombrero southwest sp space span spanAng sparkle
    spellEnd spellStart speller sphere springGreen sq square squareTabs srcNode stAng stBulletLvl stElem stack stackScale stacked standard standardContextual
    standardContextualDiscretional standardContextualHistorical standardDiscretional standardHistorical standardHistoricalDiscretional star star10 star12 star16 star24 star32
    star4 star5 star6 star7 star8 stars stars3d starsBlack starsShadowed starsTop start std stdDev stdErr stealth steelBlue stemThick step str stra straight straightConnector1
    stretch strict stripedRightArrow strips subSup subTitle subscript sum sun sunburst sunrise sunset superscript svg swCell swirligig swiss switch swooshArrow sysDash
    sysDashDot sysDashDotDot sysDot t tCtr tCtrCh tCtrDes tL tMarg tOff tR tab table tabular tags taiwan taiwaneseCounting taiwaneseCountingThousand taiwaneseDigital tan tb
    tbLrV tbRl tbRlV tbV tbl tblOfContents tbls teal teardrop tenMillions tenThousands text text1 text2 textAndBackground textArchDown textArchDownPour textArchUp
    textArchUpPour textButton textButtonPour textCanDown textCanUp textCascadeDown textCascadeUp textChevron textChevronInverted textCircle textCirclePour textCurveDown
    textCurveUp textDeflate textDeflateBottom textDeflateInflate textDeflateInflateDeflate textDeflateTop textDoubleWave1 textFadeDown textFadeLeft textFadeRight textFadeUp
    textFit textInflate textInflateBottom textInflateTop textNoShape textPlain textRingInside textRingOutside textSlantDown textSlantUp textStop textTriangle
    textTriangleInverted textWave1 textWave2 textWave4 textWrapping thai thaiAlphaParenBoth thaiAlphaParenR thaiAlphaPeriod thaiCounting thaiDist thaiDistribute thaiLetters
    thaiNumParenBoth thaiNumParenR thaiNumPeriod thaiNumbers thick thickBetweenThin thickBetweenThinLarge thickBetweenThinSmall thickThin thickThinLarge thickThinLargeGap
    thickThinMediumGap thickThinSmall thickThinSmallGap thinDiagCross thinDiagStripe thinHorzCross thinHorzStripe thinReverseDiagStripe thinThick thinThickLarge
    thinThickLargeGap thinThickMediumGap thinThickSmall thinThickSmallGap thinThickThinLargeGap thinThickThinMediumGap thinThickThinSmallGap thinThin thinVertStripe thistle
    thousands threeDEmboss threeDEngrave threePt through tif tiff tight tile title titleOnly tl tmRoot tomato toolbar top topAndBottom topMargin tornPaper tornPaperBlack tr
    trackedChanges trans transition transitional translucentPowder trapezoid tree treemap trees trellis tri triangle triangle1 triangle2 triangleCircle1 triangleCircle2
    triangleParty triangles trillions triple true turquoise twistedLines1 twistedLines2 twoCell twoColTx twoObj twoObjAndObj twoObjAndTx twoObjOverTx twoPt twoTxTwoObj tx tx1
    tx2 txAnchorHorz txAnchorHorzCh txAnchorVert txAnchorVertCh txAndChart txAndClipArt txAndMedia txAndObj txAndTwoObj txBlDir txDir txOverObj txtBox type typeAny u ui1 ui2
    ui4 ui8 uint undOvr underDot underscore undrawn unknownRelationship unlocked up upArrow upArrowCallout upDiag upDownArrow upDownArrowCallout upperLetter upperRoman upr user
    userA userB userC userD userE userF userG userH userI userJ userK userL userM userN userO userP userQ userR userS userT userU userV userW userX userY userZ uturnArrow val
    var variable variant venn verb vert vert270 vertAlign vertStripe vertTitleAndTx vertTitleAndTxOverChart vertTx verticalScroll vietnameseCounting view vine violet visible
    vml vortex w wArH wOff warmMatte warp waterfall watermarks wave waveline wavy wavyDbl wavyDouble wavyHeavy wd wdDnDiag wdUpDiag weave weavingAngles weavingBraid
    weavingRibbon weavingStrips web wedge wedgeEllipseCallout wedgeRectCallout wedgeRoundRectCallout wheat wheel whenNotActive white whiteFlowers whiteSmoke whiteTextOnBlack
    whole wholeTable wide wind window windowFrame windowText wipe wireFrame withEffect withGroup wmf woodwork wordArtVert wordArtVertRtl words x xIllusions xlsx xml xy y years
    yellow yellowGreen zanyTriangles zero zigZag zigZagStitch
    """.split()
)

# The short names that Office gives to its own namespaces, as in Requires="wps". Those with a digit, like w14, need no list.
OFFICE_PREFIXES = frozenset(
    "w r a c p m o v x wp pic mc ve dc cp dcterms dcmitype xsi xsd xml vt ds dsp dgm wps wpg wpc wpi wne wx sl ma mo mv oel aink adec asvg cx iact psuz pslz psez pvml ax lc cdr ct sha emma inkml msink we pca".split()
)
