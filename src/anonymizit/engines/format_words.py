"""The words that Word and PowerPoint files use as values, like wrap="square". None of them is a name, also when a name reads the same.

FORMAT_NAMES holds what the format calls its elements and attributes. FORMAT_ADDRESSES holds the addresses of its namespaces and relationships.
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

FORMAT_NAMES = frozenset(
    """
    AbbreviatedCaseNumber Accel Accel2 AlbumTitle AlternateContent Anchor AppVersion Application Artist Author AutoFill AutoLine AutoPict AutoScale BookAuthor BookTitle
    BroadcastTitle Broadcaster CF Camera Cancel CaseNumber ChapterNumber Characters CharactersWithSpaces Checked Choice City ClientData ColHidden Colored Column Comments
    Company Compiler Composer Conductor ConferenceName ContentType Corporate Counsel CountryRegion Court DDE Day DayAccessed Default DefaultSize Department DigSig Director
    Disabled Dismiss Distributor DocSecurity DrawAspect DropLines DropStyle Dx Edition Editor Extension Fallback FieldCodes First FirstButton FmlaGroup FmlaLink FmlaMacro
    FmlaPict FmlaRange FmlaTxbx Format Guid HLinks HeadingPairs Help HiddenSlides Horiz HyperlinkBase HyperlinksChanged Id Ignorable Inc Institution InternetSiteTitle
    Interviewee Interviewer Inventor Issue JournalName JustLastX LCID LCT Last Lines LinkType LinksUpToDate ListItem LockText Locked LockedField MMClips Manager MapOCX Max
    Medium Middle Min Month MonthAccessed MoveWithCells MultiLine MultiSel MustUnderstand NameList NoThreeD NoThreeD2 Notes NumberVolumes OLEObject ObjectID ObjectType Override
    Page Pages Paragraphs PartName PatentNumber Performer PeriodicalTitle Person PresentationFormat PrintObject ProcessContent ProducerName ProductionCompany ProgID Properties
    PublicationTitle Publisher RecalcAlways RecordingNumber RefOrder Relationship RelationshipReference Relationships RelationshipsGroupReference Reporter Requires Row
    RowHidden ScaleCrop ScriptExtended ScriptLanguage ScriptLocation ScriptText SecretEdit Sel SelType SelectedStyle ShapeID SharedDoc ShortTitle SignatureTime SizeWithCells
    Slides Source SourceId SourceType Sources StandardNumber StateProvince Station StyleName Tag Target TargetMode Template TextHAlign TextVAlign Theater ThesisType Title
    TitlesOfParts TotalTime Translator Type Types UIObj URI URL UpdateMode VScroll VTEdit Val ValidIds Value Version Visible Volume WidthMin Words Writer Year YearAccessed a
    absSizeAnchor absoluteAnchor abstractNum abstractNumId acc accPr accel accent1 accent2 accent3 accent4 accent5 accent6 accentbar accumulate action active activeRecord
    activeWritingStyle actualPg additionalCharacteristics additive addlxml addressFieldName adj adjLst adjustLineHeightInTable adjustRightInd adjusthandles advAuto advClick
    advTm after afterAutospacing afterEffect afterLines ahLst ahPolar ahXY alg algIdExt algIdExtSource algn algorithmName alias aliases align alignBordersAndEdges
    alignTablesRowByRow alignWithMargins alignment alignshape all allStyles allowOverlap allowPNG allowPng allowSpaceOfSameStyleInTable allowcomments allowincell allowoverlap
    aln alnAt alnScr alpha alphaBiLevel alphaCeiling alphaFloor alphaInv alphaMod alphaModFix alphaOff alphaOutset alphaRepl alt altChunk altChunkPr altLang altName
    alternateStyleNames althref alwaysMergeEmptyNamespace alwaysShowPlaceholderText amt anchor anchorCtr anchorId anchorLock anchorlock anchorx anchory ang angle anim animBg
    animClr animEffect animLvl animMotion animOne animRot animScale annotation annotationRef appName appearance applyBreakingRules applyToEnd applyToFront applyToSides arc
    arcTo arcsize area3DChart areaChart arg argPr argSz array arrowok ascii asciiTheme aspect aspectratio attachedSchema attachedTemplate attr attrName attrNameLst audio
    audioCd audioFile author authorId auto autoAdjust autoCaption autoCaptions autoCompressPictures autoFormatOverride autoHyphenation autoRedefine autoRev autoSpaceDE
    autoSpaceDN autoSpaceLikeWord95 autoTitleDeleted autoUpdate autoUpdateAnimBg autofitToFirstFixedWidthCell autoformat autolayout autorotationcenter avLst axId axPos axis b
    bCs bIns backWall backdepth backdrop background backward backwards balanceSingleByteDoubleByteWidth band1H band1V band2H band2V bandCol bandFmt bandFmts bandRow bar
    bar3DChart barChart barDir barPr base baseJc baseTimeUnit baseType basedOn baseline bdo bdr before beforeAutospacing beforeLines begChr behavior behaviors behindDoc between
    bevel bevelB bevelT bg bg1 bg2 bgClr bgFillStyleLst bgPr bgRef biLevel bibliography bidi bidiVisual bilevel blackAndWhite blacklevel bld bldAsOne bldChart bldDgm bldGraphic
    bldLst bldLvl bldOleChart bldP bldStep bldSub blend blinds blip blipFill blipPhldr blob blockQuote blue blueMod blueOff blur blurRad bmk body bodyDiv bodyPr bodyStyle bold
    boldItalic bookFoldPrinting bookFoldPrintingSheets bookFoldRevPrinting bookmarkEnd bookmarkIdSeed bookmarkStart bool boolVal borderBox borderBoxPr borderbottom
    borderbottomcolor borderleft borderleftcolor borderright borderrightcolor bordersDoNotSurroundFooter bordersDoNotSurroundHeader bordertop bordertopcolor bottom
    bottomFromText bottomLeft bottomRight box boxPr br bright brightness brk brkBin brkBinSub browse bstr buAutoNum buBlip buChar buClr buClrTx buFont buFontTx buNone buSzPct
    buSzPts buSzTx bubble3D bubbleChart bubbleScale bubbleSize build builtInUnit bullet bulletEnabled button bw bwMode bwmode bwnormal bwpure by cBhvr cGp cGpRule cMediaNode
    cNvCnPr cNvContentPartPr cNvCxnSpPr cNvFrPr cNvGraphicFramePr cNvGrpSpPr cNvPicPr cNvPr cNvSpPr cSld cSldViewPr cSp cTn cViewPr cachedColBalance calcOnExit calcmode
    calendar callout camera cantSplit cap caps caption captions cat catAx catLst category categoryIdx cell3D cellDel cellIns cellMerge chExt chMax chOff chOrder chPref chapNum
    chapSep chapStyle char charRg charSpace characterSet characterSpacingControl characteristic charset chart chartObject chartSpace chartTrackingRefBased checkBox checkErrors
    checkStyle checkbox checked checkedState checker childTnLst choose chr chromakey circle citation class clear clearFormatting clickAndTypeStyle clientData clientInsertedTime
    clip clippath cliptowrap close clr clrChange clrData clrFrom clrIdx clrMap clrMapOvr clrMode clrMru clrRepl clrScheme clrSchemeMapping clrSpc clrTo clrVal clsid cm cmAuthor
    cmAuthorLst cmLst cmd cmpd cnfStyle cnt cntxtAlts code coherent3DOff col colDelim colFirst colLast colOff collapse collapsed color color2 colormenu colormode colormru
    colors colorsDef colorsDefHdr colorsDefHdrLst cols column comb combine combineBrackets comboBox comment commentEx commentExtensible commentId commentRangeEnd
    commentRangeStart commentReference comments commentsEx commentsExtensible commentsIds comp compat compatLnSpc compatMode compatSetting complex concurrent cond conflictDel
    conflictIns conflictMode conformance connectString connectangles connectloc connectlocs connectortype connecttype consecutiveHyphenLimit constr constrLst constrainbounds
    cont contentPart contentStatus contentType contextualSpacing continuationSeparator contourClr contourW contrast control control1 control2 controls convMailMergeEsc
    coordorigin coordsize copies coreProperties count countBy cover cpLocks cr cropbottom cropleft cropping cropright croptop crossAx crossBetween crosses crossesAt
    cryptAlgorithmClass cryptAlgorithmSid cryptAlgorithmType cryptProvider cryptProviderType cryptProviderTypeExt cryptProviderTypeExtSource cryptSpinCount cs csCatId csTypeId
    csb0 csb1 cstate cstheme ctrlPr cubicBezTo curve custAng custClr custClrLst custDash custData custDataLst custFlipHor custFlipVert custGeom custLinFactNeighborX
    custLinFactNeighborY custLinFactX custLinFactY custRadScaleInc custRadScaleRad custScaleX custScaleY custShow custShowLst custSplit custSzX custSzY custT custUnit
    customMarkFollows customStyle customStyles customXml customXmlConflictDelRangeEnd customXmlConflictDelRangeStart customXmlConflictInsRangeEnd customXmlConflictInsRangeStart
    customXmlDelRangeEnd customXmlDelRangeStart customXmlInsRangeEnd customXmlInsRangeStart customXmlMoveFromRangeEnd customXmlMoveFromRangeStart customXmlMoveToRangeEnd
    customXmlMoveToRangeStart customXmlPr cut cx cxn cxnId cxnLst cxnSp cxnSpLocks cy d dLbl dLblPos dLbls dPr dPt dTable dashstyle data dataBinding dataModel dataSource
    dataType datastoreItem date date1904 dateAx dateFormat dateUtc dayLong dayShort ddList decel decimal decimalSymbol decorated def defJc defLockedState defPPr defQFormat
    defRPr defSemiHidden defStyle defTabSz defUIPriority defUnhideWhenUsed default defaultImageDpi defaultTabStop defaultTableStyle defaultTextStyle deg degHide del
    delInstrText delText delay delete den depthPercent desc descr description destId destOrd destination detectmouseclick dgm dgmbasetextscale dgmfontsize dgmlayout
    dgmlayoutmru dgmnodekind dgmscalex dgmscaley dgmstyle diagram diamond diff differentFirst differentOddEven diffusity dir directFormattingOnNumbering
    directFormattingOnParagraphs directFormattingOnRuns directFormattingOnTables dirty discardImageEditingData dispBlanksAs dispDef dispEq dispRSqr dispUnits dispUnitsLbl
    displacedByCustomXml display displayBackgroundShape displayHangulFixedWidth displayHorizontalDrawingGridEvery displayText displayVerticalDrawingGridEvery dissolve dist
    distB distL distR distT distance div divBdr divId divs divsChild dk1 dk2 dllVersion dm doNotAllowInsertDeleteSection doNotAutoCompressPictures doNotAutofitConstrainedTables
    doNotBreakConstrainedForcedTable doNotBreakWrappedTables doNotDemarcateInvalidXml doNotDisplayPageBoundaries doNotEmbedSmartTags doNotExpandShiftReturn doNotHyphenateCaps
    doNotIncludeSubdocsInStats doNotLeaveBackslashAlone doNotOrganizeInFolder doNotRelyOnCSS doNotSaveAsSingleFile doNotShadeFormData doNotSnapToGridInCell
    doNotSuppressBlankLines doNotSuppressIndentation doNotSuppressParagraphBorders doNotTrackFormatting doNotTrackMoves doNotUseEastAsianBreakRules
    doNotUseHTMLParagraphAutoSpacing doNotUseIndentAsNumberingTabStop doNotUseLongFileNames doNotUseMarginsForDrawingGridOrigin doNotValidateAgainstSchema
    doNotVertAlignCellWithSp doNotVertAlignInTxbx doNotWrapTextWithPunct docDefaults docGrid docId docLocation docPart docPartBody docPartCategory docPartGallery docPartList
    docPartObj docPartPr docPartUnique docParts docPr docVar docVars document documentProtection documentType done doubleclicknotify doughnutChart downBars dpi draft drawAspect
    drawing drawingGridHorizontalOrigin drawingGridHorizontalSpacing drawingGridVerticalOrigin drawingGridVerticalSpacing drop dropCap dropDownList dropLines dropauto ds
    dstrike dt duotone dur durableId dx dxaOrig dy dyaOrig dynamicAddress dz e ea eaLnBrk eastAsia eastAsiaTheme eastAsianLayout ed edGrp edge edit editAs editas edited effect
    effectClrLst effectDag effectExtent effectLst effectRef effectStyle effectStyleLst element else em embed embedBold embedBoldItalic embedItalic embedRegular embedSystemFonts
    embedTrueTypeFonts embeddedFont embeddedFontLst emboss embosscolor empty enabled encoding end endA endAngle endChars endChr endCondLst endCxn endParaRPr endPos endSnd
    endSync endarrow endarrowlength endarrowwidth endcap endnote endnotePr endnoteRef endnoteReference endnotes enforcement entityPicker entry entryMacro eqArr eqArrPr eqn
    equalWidth equation equationxml err errBarType errBars errDir errValType error evenAndOddHeaders evenFooter evenHBand evenHeader evenVBand evt evtFilter excl exitMacro
    explosion ext extLst extent externalData extraClrScheme extraClrSchemeLst extrusion extrusionClr extrusionH extrusionOk extrusioncolor extrusionok f fHdr fLocksText
    fLocksWithSheet fName fPr fPrintsWithSheet fPublished facet fact fade fadeDir family ffData fgClr fieldCodes fieldMapData filetime fill fillClrLst fillOverlay fillRect
    fillRef fillStyleLst fillToRect fillcolor filled fillok filltype filter first firstCol firstColumn firstFooter firstHeader firstLine firstLineChars firstPageNumber firstRow
    firstRowFirstColumn firstRowLastColumn firstSliceAng firstSlideNum fitText fitpath fitshape flatBorders flatTx fld fldChar fldCharType fldData fldLock fldSimple flip flipH
    flipV floor fltVal fmla fmt fmtId fmtScheme fmtid focus focusposition focussize folHlink followColorScheme followedHyperlink font fontAlgn fontKey fontRef fontScale
    fontScheme fontSz fonts footer footerReference footnote footnoteColumns footnoteLayoutLikeWW8 footnotePr footnoteRef footnoteReference footnotes for forEach forName forceAA
    forceUpgrade forcedash foredepth forgetLastTabAlignment formProt format formatCode formatting formsDesign formulas forward fov frame frameLayout framePr frameSlides
    frameset framesetSplitbar from fromWordArt ftr fullDate fullScrn func funcPr g gain gallery gamma gap gapDepth gapWidth gd gdLst gdRefAng gdRefR gdRefX gdRefY gfxdata
    glossaryDocument glow gradFill gradientshapeok grammar graphic graphicData graphicEl graphicFrame graphicFrameLocks gray grayscale grayscl green greenMod greenOff gridAfter
    gridBefore gridCol gridSpacing gridSpan group groupChr groupChrPr grouping grow growAutofit grpFill grpId grpSp grpSpLocks grpSpPr gs gsLst guid guide guideLst gutter
    gutterAtTop h hAnchor hAnsi hAnsiTheme hMerge hMode hPercent hR hRule hSpace handles handoutMaster handoutMasterId handoutMasterIdLst hanging hangingChars hangingPunct
    hasCustomPrompt hash hashData hashValue hdr hdrShapeDefaults headEnd header headerFooter headerReference headerSource headers heading headingStyles helpText hf hiLowLines
    hidden hiddenSlides hideBot hideGeom hideGrammaticalErrors hideLastTrans hideLeft hideMark hideRight hideSpellingErrors hideTop hierBranch highlight highlightClick hint
    history hlink hlinkClick hlinkHover hlinkMouseOver holeSize horizontalDpi horzAnchor horzBarState horzOverflow how hps hpsBaseText hpsRaise hr hralign href hrnoshade hrpct
    hrstd hsl hslClr htmlPubPr hue hueDir hueMod hueOff hyperlink hyphenationZone i i1 i2 i4 i8 iCs id idcntr iddest idmap idref idsrc idx if ignoreMixedContent ilvl image
    imagealignshape imageaspect imagedata imagesize imgH imgSz imgW imprint ind indent initials ink inkAnnotations inkTgt inline innerShdw ins insDel inset insetmode insetpen
    insetpenok insideH insideV instr instrText int intLim intVal intelligentPlaceholder interSp intercept intraSp inv invGamma invalEndChars invalStChars invalidUrl
    invertIfNegative invx invy isComment isLgl isNarration isPhoto iscomment issignatureline italic itemID iterate jc joinstyle keepLines keepNext kern keywords kinsoku kiosk
    kumimoji kx ky l lBounds lIns lMargin label lang lastClr lastCol lastColumn lastIdx lastModifiedBy lastPrinted lastRenderedPageBreak lastRow lastRowFirstColumn
    lastRowLastColumn lastValue lastView lat latentStyles latin latinLnBrk layout layoutDef layoutDefHdr layoutDefHdrLst layoutInCell layoutNode layoutRawTableWidth
    layoutTableRowsApart layoutTarget lblAlgn lblOffset leader leaderLines left leftChars leftFromText legacy legacyDrawingHF legacyIndent legacySpace legend legendEntry
    legendPos len length lengthspecified lid ligatures lightRig lightface lightharsh lightharsh2 lightlevel lightlevel2 lightposition lightposition2 lim limLoc limLow limLowPr
    limUpp limUppPr limo lin linClrLst line line3DChart lineChart linePitch lineRule lineTo lineWrapLikeWord6 lines linestyle link linkStyles linkTarget linkToQuery
    linkedToFile linkedTxbx listEntry listItem listSeparator lit lkTxEntry ln lnB lnBlToTr lnDef lnL lnNumType lnR lnRef lnSpc lnSpcReduction lnStyleLst lnT lnTlToBr lnTo lo
    loCatId loTypeId lock locked lockedCanvas lockedField lockrotationcenter logBase lon longDesc loop lpstr lpwstr lsdException lstStyle lt1 lt2 lum lumMod lumOff lvl lvl1pPr
    lvl2pPr lvl3pPr lvl4pPr lvl5pPr lvl6pPr lvl7pPr lvl8pPr lvl9pPr lvlJc lvlOverride lvlPicBulletId lvlRestart lvlText m mPr macro mailAsAttachment mailMerge mailSubject
    mainDocumentType majorFont majorGridlines majorTickMark majorTimeUnit majorUnit manifestLocation manualLayout map mappedName marB marBottom marH marL marLeft marR marRight
    marT marTop marW marker markup master masterClrMapping masterRel matchSrc matchingName mathFont mathPr matrix max maxAng maxDist maxLength maxR maxX maxY mc mcJc mcPr mcs
    metal meth method min minAng minR minVer minX minY minorFont minorGridlines minorTickMark minorTimeUnit minorUnit minus minusx minusy mirrorIndents mirrorMargins miter
    miterlimit mod modelId modifyVerifier monthLong monthShort moveFrom moveFromRangeEnd moveFromRangeStart moveTo moveToRangeEnd moveToRangeStart moveWith movie mr
    multiLevelType multiLine multiLvlStrCache multiLvlStrRef mute mwSmallCaps n name namespaceuri nary naryLim naryPr neCell new newsflash next nextAc nextCondLst nlCheck
    noAdjustHandles noAutofit noBorder noBreak noBreakHyphen noChangeArrowheads noChangeAspect noChangeShapeType noColumnBalance noCrop noDrilldown noEditPoints noEndCap
    noEndnote noExtraLineSpacing noFill noGrp noHBand noLabel noLeading noLineBreaksAfter noLineBreaksBefore noMove noMultiLvlLbl noProof noPunctuationKerning noResize
    noResizeAllowed noRot noSelect noSpaceRaiseLower noSpellErr noTabHangInd noTextEdit noUngrp noVBand noWrap nodePh nodeType nor norm normAutofit normalEastAsianFlow
    normalViewPr normalizeH notTrueType notes notesMaster notesMasterId notesMasterIdLst notesStyle notesSz notesTextViewPr notesViewPr nsid null num numCache numCol numFmt
    numForm numId numIdMacAtCleanup numLit numPicBullet numPicBulletId numPr numRef numRestart numSld numSpacing numStart numStyleLink numbering numberingChange numberingStyles
    nvContentPartPr nvCxnSpPr nvGraphicFramePr nvGrpSpPr nvPicPr nvPr nvSpPr nwCell oMath oMathPara oMathParaPr objDist object objectDefaults objectEmbed objectLink oblob
    obscured oddFooter oddHBand oddHeader oddVBand odso ofPieChart ofPieType off offset offset2 offsetFrom old ole oleChartEl oleObj oleicon oleid on oneCellAnchor oned op
    opEmu opacity opacity2 optimizeForBrowser order orgChart organizeInFolders orient orientation orientationangle origin original ostorage ostream other otherStyle outerShdw
    outline outlineLvl outlineViewPr oval overflowPunct overlap overlay override overrideClrMapping p pBdr pPr pPrChange pPrDefault pRg pStyle pageBreakBefore pageMargins
    pageSetup panose panose1 paperHeight paperSize paperSrc paperWidth par parTransId paraId paraIdParent param path pathEditMode pathLst pattFill penClr people percent period
    permEnd permStart person personal personalCompose personalReply perspective pgBorders pgMar pgNum pgNumType pgSz ph phant phantPr phldr phldrT photoAlbum pic picLocks pict
    picture pictureFormat pictureOptions pictureStackUnit pid pie3DChart pieChart pitch pitchFamily pivotFmt pivotFmts pivotSource pixelsPerInch placeholder plane plcHide
    plotArea plotVisOnly plus points polar polyline pos posOffset position positionH positionV postSp prLst prSet preSp preferRelativeResize preferSingleView preferrelative
    prefixMappings presAssocID presId presLayoutVars presName presOf presStyleCnt presStyleIdx presStyleLbl presenceInfo present presentation presentationPr preserve
    presetClass presetID presetSubtype prevAc prevCondLst pri print printBodyTextBeforeHeader printColBlack printFormsData printFractionalCharacterWidth printPostScriptOverText
    printSettings printTwoOnOne printerSettings prnPr prnWhat progId progress proofErr proofState property props3d protection provid providerId proxy prst prstClr prstDash
    prstGeom prstMaterial prstShdw prstTxWarp pt ptCount ptLst ptType ptab ptsTypes pull push qFormat qs qsCatId qsTypeId quadBezTo query quickTimeFile r r4 r8 rAng rAngAx rCtr
    rFonts rIns rMargin rPr rPrChange rPrDefault rSp rSpRule rStyle rad radPr radarChart radarStyle radiusrange random randomBar rctx readModeInkLockDown recipientData
    recipients recolor recolortarget recommended rect red redMod redOff ref refFor refForName refPtType refType reflection regroupid regrouptable regular rel relIds relOff
    relSizeAnchor relation relationtable relativeFrom relativeHeight relativeTo relid relyOnVML relyOnVml removeDateAndTime removePersonalInfoOnSave removePersonalInformation
    render repeatCount repeatDur repeatingSection repeatingSectionItem resId resizeGraphics resizeHandles restart restartNumberingAfterBreak restoredLeft restoredTop result rev
    reverse revision revisionView rgb rich richText rig right rightChars rightFromText rot rotWithShape rotX rotY rotate rotation rotationangle rotationcenter round
    roundedCorners roundrect row rowOff rowSpan rsid rsidDel rsidP rsidR rsidRDefault rsidRPr rsidRoot rsidSect rsidTr rsids rt rtl rtlCol rtlGutter rtn ruby rubyAlign rubyBase
    rubyPr rule ruleLst rules s sPre sPrePr sSub sSubPr sSubSup sSubSupPr sSup sSupPr salt saltData saltValue sampData sat satMod satOff saveFormsData saveInvalidXml
    savePreviewPicture saveSmartTagsAsXml saveSubsetFonts saveThroughXslt saveXmlDataOnly scale scaleToFitPaper scaled scaling scatterChart scatterStyle scene3d schema
    schemaLanguage schemaLibrary schemaLocation schemaRef schemaRefs schemeClr scr scrgbClr script scrollbar sdt sdtContent sdtEndPr sdtPr seCell secondPiePt secondPieSize
    sectPr sectPrChange sectionTitle selectFldWithFirstOrLastChar selection semiHidden sep sepChr separator seq ser serAx serLines seriesIdx serverSldId serverSldModifiedTime
    serverZoom set settings shade shadeToTitle shadow shadowcolor shadowok shape shapeDefaults shapeId shapeLayoutLikeWW8 shapedefaults shapeid shapelayout shapetype shd
    shininess show showAnimation showAsIcon showBreaksInFrames showBubbleSize showCaptions showCatName showComments showDLblsOverMax showEnvelope showFormatting showGuides
    showHorzBorder showKeys showLeaderLines showLegendKey showMasterPhAnim showMasterSp showNarration showNegBubbles showOutline showOutlineIcons showPercent showPr
    showScrollbar showSerName showSpeakerNotes showSpecialPlsOnTitleSld showVal showVertBorder showWhenStopped showXMLTags showingPlcHdr showsigndate shp sibTransId side
    sideWall sig signatureline signinginstructions signinginstructionsset sigprovurl simplePos singleclick size sizeAuto sizeRepresents skew skewamt skewangle sld sldAll sldId
    sldIdLst sldLayout sldLayoutId sldLayoutIdLst sldLst sldMaster sldMasterId sldMasterIdLst sldNum sldRg sldSyncPr sldSz sldTgt slideViewPr smallCaps smallFrac smartTag
    smartTagPr smartTagType smartTags smooth smtClean smtId snapToGrid snapToObjects snapVertSplitter snd sndAc sndTgt softEdge softHyphen solidFill solutionID sorterViewPr
    sourceFileName sourceLinked sp sp3d spAutoFit spDef spLocks spPr spTgt spTree space spaceForUL spacing spacingInWholePoints spc spcAft spcBef spcCol spcFirstLastPara spcPct
    spcPts spd specVanish specularity spelling spid spidmax spinCount spinValue split splitPgBreakAndParaMark splitPos splitType spokes spt src srcId srcOrd srcRect srgbClr st
    stA stAng stCondLst stCxn stPos stSnd start startAngle startAt startChars startOverride startarrow startarrowlength startarrowwidth statusText step stockChart storage
    storeItemChecksum storeItemID storeMappedDataAs strCache strLit strRef strVal stream stretch strictFirstAndLastChars strike strikeBLTR strikeH strikeTLBR strikeV string
    strips stroke strokecolor stroked strokeok strokeweight sty style styleData styleDef styleDefHdr styleDefHdrLst styleId styleLbl styleLink styleLockQFSet styleLockTheme
    styleName stylePaneFormatFilter stylePaneSortMethod styleSet styles stylesInUse stylisticSets sub subDoc subFontBySize subHide subSp subTnLst subsetted suff suggestedsigner
    suggestedsigner2 suggestedsigneremail summaryLength sup supHide suppressAutoHyphens suppressBottomSpacing suppressLineNumbers suppressOverlap suppressSpBfAfterPgBrk
    suppressSpacingAtTopOfPage suppressTopSpacing suppressTopSpacingWP surface3DChart surfaceChart swAng swCell swapBordersFacingPages switch sx sy sym symEx symbol
    syncBehavior sysClr sz szCs t t1 t2 tIns tab tabIndex tabLst table tableStyle tableStyleId tableStyles tablelimits tableproperties tabs tag tagLst tags tailEnd target
    targetScreenSz targetscreensize tav tavLst tbl tblBg tblBorders tblCaption tblCellMar tblCellSpacing tblDescription tblGrid tblGridChange tblHeader tblInd tblLayout tblLook
    tblOverlap tblPr tblPrChange tblPrEx tblPrExChange tblStyle tblStyleColBandSize tblStyleLst tblStylePr tblStyleRowBandSize tblW tblpPr tblpX tblpXSpec tblpY tblpYSpec tc
    tcBdr tcBorders tcFitText tcMar tcPr tcPrChange tcStyle tcTxStyle tcW temporary tentative text textAlignment textDirection textFill textId textInput textOutline textborder
    textbox textboxTightWrap textboxrect textdata textlink textpath textpathok tgtEl tgtFrame theme themeColor themeElements themeFill themeFillShade themeFillTint
    themeFontLang themeManager themeOverride themeShade themeTint thickness thresh thruBlk tickLblPos tickLblSkip tickMarkSkip tile tileRect time timing tint title titlePg
    titleStyle tl2br tm tmAbs tmFilter tmPct tmpl tmplLst tn tnLst to tooltip top top3HeadingStyles topFromText topLeft topLinePunct topRight tplc tr tr2bl trHeight trPr
    trPrChange track trackRevisions transition transp trendline trendlineLbl trendlineType trim truncateFontHeightsLikeWP6 twoCellAnchor tx tx1 tx2 txBody txBox txDef
    txEffectClrLst txEl txFillClrLst txLinClrLst txPr txSp txStyles txbx txbxContent ty type typeface types u uBounds uFill uFillTx uLn uLnTx udl ui1 ui2 ui4 ui8 uiExpand
    uiPriority uint ulTrailSpace uncheckedState underlineTabInNumList ungrouping unhideWhenUsed uniqueId uniqueTag up upBars upDownBars updateAutomatic updateFields updateMode
    upright uri url usb0 usb1 usb2 usb3 useA useAltKinsokuLineBreakRules useAnsiKerningPairs useBgFill useDef useFELayout useFirstPageNumber useLongFilenames
    useNormalStyleForList usePrinterMetrics useSingleBorderforContiguousCells useSpRect useTimings useWord2002TableStyleRules useWord97LineBreakRules useXSLTWhenSaving
    userDrawn userId userInterface userShapes userdrawn userhidden v vAlign vAnchor vMerge vMergeOrig vSpace val valAx value valueType vanish varLst varScale variant varyColors
    vector vendorID version vert vertAlign vertAnchor vertBarState vertCompress vertJc vertOverflow verticalDpi verticies video videoFile view view3D viewMergedData viewPr
    viewpoint viewpointorigin visibleStyles vocabulary vol vstream w wAfter wBefore wMode wR wavAudioFile webExtensionCreated webExtensionLinked webHidden webPr webSettings
    wedge weight wgp wheel whole wholeTbl widowControl width wipe wireframe wordWrap wpJustification wpSpaceWidth wpc wrap wrapIndent wrapNone wrapPolygon wrapRight wrapSquare
    wrapText wrapThrough wrapTight wrapTopAndBottom wrapTrailSpaces wrapcoords writeProtection wsDr wsp x xAlign xMode xVal xfrm xfrmType xpath xrange xscale y yAlign yMode
    yVal yearLong yearShort yrange z zOrder zOrderOff zeroAsc zeroDesc zeroWid zoom zoomContents
    """.split()
)

_FAMILIES = {
    "http://schemas.openxmlformats.org/package/2006/": """
    content-types digital-signature metadata/core-properties relationships relationships/metadata/core-properties relationships/metadata/thumbnail relationships/digital-signature/certificate
    relationships/digital-signature/origin relationships/digital-signature/signature""",
    "http://schemas.openxmlformats.org/officeDocument/2006/": """
    bibliography characteristics custom-properties customXml docPropsVTypes extended-properties math relationships sharedTypes""",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/": """
    aFChunk attachedTemplate audio chart chartUserShapes commentAuthors comments control custom-properties customXml customXmlProps diagramColors diagramData diagramLayout diagramQuickStyle endnotes
    extended-properties externalLink font fontTable footer footnotes frame glossaryDocument handoutMaster header htmlPubSaveAs hyperlink image mailMergeHeaderSource mailMergeSource notesMaster notesSlide
    numbering officeDocument oleObject package presProps printerSettings recipientData settings slide slideLayout slideMaster slideUpdateInfo styles subDocument tableStyles tags theme themeOverride transform
    video viewProps vmlDrawing webSettings worksheet""",
    "http://schemas.openxmlformats.org/": """
    drawingml/2006/chart drawingml/2006/chartDrawing drawingml/2006/compatibility drawingml/2006/diagram drawingml/2006/lockedCanvas drawingml/2006/main drawingml/2006/picture
    drawingml/2006/spreadsheetDrawing drawingml/2006/table drawingml/2006/wordprocessingDrawing markup-compatibility/2006 presentationml/2006/main presentationml/2006/ole schemaLibrary/2006/main
    spreadsheetml/2006/main wordprocessingml/2006/main""",
    "http://schemas.microsoft.com/office/word": """
    /2003/auxHint /2003/wordml /2003/wordml/sp2 /2006/wordml /2010/wordml /2010/wordprocessingCanvas /2010/wordprocessingDrawing /2010/wordprocessingGroup /2010/wordprocessingInk
    /2010/wordprocessingShape /2012/wordml /2012/wordprocessingDrawing /2015/wordml/symex /2016/wordml/cid /2018/wordml /2018/wordml/cex /2020/wordml/sdtdatahash /2023/wordml/word16du
    /2024/wordml/sdtformatlock""",
    "http://schemas.microsoft.com/office/drawing/": """
    2007/8/2/chart 2008/diagram 2010/chartDrawing 2010/compatibility 2010/diagram 2010/main 2010/picture 2010/slicer 2012/chart 2012/chartStyle 2012/main 2012/timeslicer 2013/main/command 2014/chart
    2014/chart/ac 2014/chartex 2014/main 2015/06/chart 2015/9/8/chartex 2015/10/21/chartex 2016/5/9/chartex 2016/5/10/chartex 2016/5/11/chartex 2016/5/12/chartex 2016/5/13/chartex 2016/5/14/chartex
    2016/11/diagram 2016/11/main 2016/12/diagram 2016/SVG/main 2016/ink 2017/03/chart 2017/decorative 2017/model3d 2018/animation 2018/hyperlinkcolor 2018/sketchyshapes 2020/classificationShape
    2021/oembed""",
    "http://schemas.microsoft.com/office/powerpoint/": """
    2010/main 2012/main 2012/roamingSettings 2013/main/command 2014/main 2015/09/main 2015/10/main 2015/main 2016/11/main 2018/8/main 2019/9/main/command 2020/02/main""",
    "http://schemas.microsoft.com/office/": """
    2006/metadata/contentType 2006/metadata/longProperties 2006/metadata/properties 2006/metadata/properties/metaAttributes 2006/documentManagement/types 2006/relationships/ui/extensibility
    2007/relationships/diagramDrawing 2007/relationships/hdphoto 2007/relationships/media 2007/relationships/stylesWithEffects 2007/relationships/ui/extensibility 2011/relationships/chartColorStyle
    2011/relationships/chartStyle 2011/relationships/commentsExtended 2011/relationships/people 2011/relationships/webextension 2011/relationships/webextensiontaskpanes 2014/relationships/chartEx
    2015/10/relationships/revisionInfo 2016/09/relationships/commentsIds 2016/11/relationships/changesInfo 2017/06/relationships/model3d 2017/10/relationships/threadedComment
    2018/08/relationships/commentsExtensible 2018/10/relationships/authors 2018/10/relationships/comments 2019/04/relationships/documenttasks 2019/extlst 2020/02/relationships/classificationlabels
    2020/10/relationships/intelligence 2020/mipLabelMetadata mac/drawingml/2008/main mac/drawingml/2011/main mac/office/2008/main spreadsheetml/2009/9/main spreadsheetml/2010/11/main thememl/2012/main
    webextensions/taskpanes/2010/11 webextensions/webextension/2010/11 word""",
    "http://schemas.microsoft.com/ink/2010/": "main",
    "http://www.w3.org/": "1998/Math/MathML 1999/xhtml 1999/xlink 2000/svg 2001/XMLSchema 2001/XMLSchema-instance 2003/InkML TR/REC-html40 XML/1998/namespace",
    "http://purl.org/dc/": "dcmitype/ elements/1.1/ terms/",
    "http://": "customooxmlschemas.google.com/ www.wps.cn/officeDocument/2013/wpsCustomData",
    "urn:schemas-microsoft-com:": "mac:vml office:access office:activation office:excel office:office office:powerpoint office:smarttags office:word vml",
}
FORMAT_ADDRESSES = frozenset(start + end for start, ends in _FAMILIES.items() for end in ends.split())

# The short names that Office gives to its own namespaces, as in Requires="wps". Those with a digit, like w14, need no list.
OFFICE_PREFIXES = frozenset(
    "w r a c p m o v x wp pic mc ve dc cp dcterms dcmitype xsi xsd xml vt ds dsp dgm wps wpg wpc wpi wne wx sl ma mo mv oel aink adec asvg cx iact psuz pslz psez pvml ax lc cdr ct sha emma inkml msink we pca".split()
)
