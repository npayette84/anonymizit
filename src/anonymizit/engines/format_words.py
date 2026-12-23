"""The words that Word and PowerPoint files use as values, like wrap="square". Longer values are made of these: "mediumDashDot".

They come from the published schemas of the format (ECMA-376), and from newer values that Office writes. None of them is a name, also when a name reads the same.
"""

FORMAT_WORDS = frozenset(
    """
    a abjad above accent acct action active address administrators aes af aft after air aiueo alice align all almond along alpha alternate always anchor ancst and ang angle
    angles anim antique ants any app apples aqua aquamarine ar arabic arc arch arched area around arr arrow art ascii asia asst at audio auto autofit avg axis azure b baby back
    background backward baht bal balanced balloon balloons band banner bar base based baseline basic bats bb bef before beg begin beginning beige below bend beneath bent beside
    best between bevel bg bi bib bidi billions bin birds bisque bk bkgd bkpt bl black blanched blank blink block blocks blue blush bmp body bold bolt book bool border bot both
    bottle bottom bounding box br brace bracket braid branch breadth brick bright brown browser bstr bt btn bug bul bulb bullet bullseye burly butterfly button bw by c cabins
    cadet cake calculated call callout can candy canvas caption card cardinal cascade cat catalog category ccw cell celtic center centered certificate ch chain champagne
    changes char character chars chart chartreuse check checked checkered chevron chicago chiffon child chilly chinese chocolate chord chosung christmas chs cht circle circles
    circular classic classical clean clear click clip clips clocks cloud clr clsid clustered cnt cnv col collate colon color colors cols column comma comments compass
    compatible composite compress cone cones confetti conn connector consonants cont content contents contextual continuation continue continuous contrast contrasting
    contributors convex cool coral corn corner cornflower cornsilk counting coupon cover crazy cream creatures crimson cross ctr cube cup curly current curve curved cust custom
    cutout cw cy cyan cycle cylinder d daisies dark darken dash dashed dashes database date days db dbl de dec decagon decimal decision deco decorative deep def default deflate
    delay depth des dev dgm diag diam diamond diamonds digital dim dir dirty discrete discretional disk display dist distribute divide divot dk dmnd dn do doc document docx
    dodecagon dodger dollar donut dot dots dotted double down drab drop drum dst dt dxa e ea each earth east eclipsing edge edit editors effect eggs el elbow elem ellipse
    ellipsis em email emboss emf emph en enabled enclosed end english entr envelopes eq equ equal err error even everyone evt exact exclusive exit exp extract extreme f face
    facing factor fade fallback false fancy fans fast favor fax ff filetime filled film firebrick firecrackers first fish fit fixed flat fld flight flood floral flow flowers
    fmla fol folded follow followed font forest form forms forward four fraktur frame freeze freezing french from front ftr ftrs fuchsia full fullstop funky funnel g gainsboro
    ganada gap ge gear gems ghost gif gingerbread glass glow gold goldenrod gr gradient gram grav gray grays grayscale green gregorian grey grid group gt gte h ha hagaki
    hairline half handles handmade handout handouts hang hanging hard harsh hash hats hdr hdrs head heart hearts heavy hebrew heebie help heptagon heroic hex hexagon hidden
    hide hier high highlight hijri hindi historical hlink hold holly home honeydew horizontal horz hot house hqprint hsl hundred hundreds hybrid hyperlink hyphen hypnotic i ice
    icon id ideograph ignore illusions img in inactive inclusive indefinite indent indian indigo inflate info information init inline inner input insects inset inside int
    interactive internal inv inverse inverted iroha irregular isometric isosceles italic ivory j japan japanese jeebies jpeg jpg jpn junction just k kana kashida khaki knotwork
    kor korea korean l labels lace lady landscape large largest last lavender lawn layout lc ld le leaf least ledger left legacy legal legend lemon less letter letters level lg
    light lighten lightning lights lign lime lin line linear linen lines lining link ln locked log long low lower lpstr lpwstr lr lt lte ltr ltra lu lvl m macro magenta
    magnetic mailing main major man manual map maple mar marg margin margins marker maroon marquee master match math matte max maximized maze mboss me med media mediacall
    medium menu merge metal mid middle midline midnight millions min minimized minor mint minus mirror misty miter moccasin moderately modern mongolian monospace months moon
    moons morning mosaic most mouse movie moving muffins mult multidocument multilevel multiply music n name nar narrow native navajo navy ne neq never new next ngrave nil no
    node non none norm normal northwest not notched note notes nothing notice nsi null num number numbering numbers nw o obj oblique octagon odd of off offline offpage old
    olive on once one online only open operation or orange orchid ordinal org orgchart orthographic out outer outline output outset outside oval ovals over overflow overhead
    overlap override ovr owners p pacifier packages pad page pages pair pale palms pansy papaya paper papyrus par paragraph parallel parallelogram paren parent pareto parts
    party path pattern pct peach pencils pentagon people percent percentage period perspective peru pg ph pic picture pie pin pink pins placeholder plaid plain plaque plastic
    plate plc plum plus png poinsettias poly portrait pos postage pour powder power preced predefined pref preparation pres presentation preserve prev previous prim print
    printer priority process proportional pt pts puff pumpkin punched punctuation purple push pyra pyramid pyramids q quad quadrants quarter quick r radial ratio rattle rd read
    rect rectangles red region regular rel relationship relative relaxed rels remove repeat repl resize rest restart restored return rev reverse rgb ribbon riblet right ring
    rings rl rnd roman room root rose roses rosy rot round rout row rows royal rsa rt rtl rtla ru russian s saddle safari saka salmon same sandy sawtooth scale scallops scared
    screen script scroll sdt se sea seal seattle sec sect section seek segments self separate separator seq series shadow shadowed shape shapes sharks shdw shell shimmer
    shingle shorebird short shp sib sides sienna sigma silver simplified single skip skw sky skyrocket slant slate sld slice slide slidenum slides slip slope slow sm small
    smiley smoke smoking smooth snake snap sng snip snow snowflake snowflakes soft softmetal solid sombrero sort sorter sound southwest sp space span sparkle spell speller
    sphere spring sq square squares src st stack stacked stamp standard star stars start std stealth steel stem step stitch stop storage str stra straight streamers stretch
    strict strike stripe striped strips stroked sty style sub subscript sum summing sun sunburst sunrise sunset sup superscript svg sw swirligig swiss swoosh sys sz t tab table
    tabs tabular tags tail taiwan taiwanese tan tape tb tbl tbls teacup teal teardrop teeth ten terminator text thai thick thin thistle thousand thousands three through
    thumbnail tif tiff tight tile time timed tiny title tl tm to tomato toolbar toothed top torn tr tracked tracks traditional trans transition transitional translucent
    trapezoid tree treemap trees trellis tri triangle triangles trillions triple true turquoise twisted two tx txt type u uc ui uint und under underscore undrawn unknown
    unlocked unscaled up upper upr us user uturn v val var variable variant venn verb vert vertical vietnamese view vine violet vml vowels w warm waterfall watermarks wave
    waveline waving wavy wd weave weaving web wedge wheat when whip whisker white whole wide width window wire wireframe with wmf wood woodwork word words workspace wrapping x
    xlit xlsx xml xo xy y years yellow yes yo z zag zany zero zig zodiac
    """.split()
)
