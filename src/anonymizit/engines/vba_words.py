"""Words of the language of macros and of the programs it drives. They are no names, and a macro stops working without them."""

from __future__ import annotations

import re

# Everything here is compared in small letters.
LANGUAGE = frozenset(
    """addressof alias and any appactivate as attribute base beep binary boolean byref byte byval call case chdir chdrive close compare const currency date debug decimal declare defbool defbyte defcur defdate defdbl defdec
    defint deflng deflnglng deflngptr defobj defsng defstr defvar deletesetting dim do double each else elseif empty end endif enum eqv erase error event exit explicit false filecopy for friend function get global gosub goto
    if imp implements in input integer is kill let lib like line load lock long longlong longptr loop lset me mid midb mkdir mod module name new next not nothing null object on open option optional or output paramarray
    preserve print private property ptrsafe public put raiseevent random randomize read redim rem reset resume return rmdir rset savesetting seek select sendkeys set setattr shared single static step stop string sub tab spc
    text then time to true type typeof unload unlock until variant vba7 vba6 win64 win32 win16 mac wend while width with withevents write xor
    abs array asc ascb ascw atn callbyname cbool cbyte ccur cdate cdbl cdec choose chr chrb chrw cint clng clnglng clngptr command cos createobject csng cstr curdir cvar cverr dateadd datediff datepart dateserial datevalue day
    ddb dir doevents environ eof err exp fileattr filedatetime filelen filter fix format formatcurrency formatdatetime formatnumber formatpercent freefile fv getallsettings getattr getobject getsetting hex hour iif imestatus
    inputb inputbox instr instrb instrrev int ipmt irr isarray isdate isempty iserror ismissing isnull isnumeric isobject join lbound lcase left leftb len lenb loc lof log ltrim macid macscript minute mirr monthname month msgbox
    now nper npv objptr oct partition pmt ppmt pv qbcolor rate replace rgb right rightb rnd round rtrim second sgn shell sin sln space split sqr str strcomp strconv strptr strreverse syd tan timer timeserial timevalue trim
    typename ubound ucase val varptr vartype weekday weekdayname year""".split()
)

# Objects, properties and methods of Excel, of the form controls and of the libraries that macros use most.
OBJECTS = frozenset(
    """accelerator activate activecell activechart activecontrol activepane activeprinter activesheet activewindow activeworkbook activex add addchart addchart2 addcomment addin addins additem addline addnew addpicture address
    addresslocal addshape addtextbox adjustments adodb advancedfilter after alignment allowdeletingcolumns allowdeletingrows allowfiltering allowformattingcells allowformattingcolumns allowformattingrows allowinsertingcolumns
    allowinsertingrows allowsorting allowusingpivottables application applydatalabels appendchunk append arrange areas argumentname askToUpdateLinks attachments auto_activate auto_close auto_deactivate auto_open autocorrect
    autofill autofilter autofiltermode autofit automatic automationsecurity autoscalefont autosize autotab average averageif averageifs axes axistitle backcolor backstyle bcc before begingroup begintrans bcolor body bodyformat
    bold bof book books border borderaround borders borderstyle bottom bottommargin bringtofront build builtindocumentproperties busy button buttons calculate calculatebeforesave calculatefull calculation calculationstate
    calculationversion caller cancel cancelerror caption categories cc cell cells centerfooter centerheader centerhorizontally centervertically change changefilaccess changelink characters chart chartarea chartobject chartobjects
    charts charttitle charttype checkbox checkboxes checked checkspelling class clear clearall clearcomments clearcontents clearformats clearhyperlinks clearnotes clearoutline click clipboard closefile codemodule codename
    codename collection color colorindex colors column columncount columnheads columns columnwidth columnwidths combobox comboboxes command commandbar commandbarbutton commandbarcontrols commandbars commandbutton commandtext
    commandtimeout commandtype comment comments committrans comparemode composite computername conflictresolution connect connection connections connectionstring connectiontimeout consolidate container control controls
    controlsource controltiptext convertformula copy copyfile copyfolder copyfromrecordset copyhere copyobjectsaftercells copypicture correct count counta countif countifs countlarge countoflines createfolder createitem
    createparameter createtextfile createworkspace creator currentarray currentfilename currentpage currentregion currentx currenty cursorlocation cursortype custom customdocumentproperties customorder customproperties
    customxmlparts cut cutcopymode cycle data database databodyrange dataentrymode datafield datalabel datalabels dataobject dataobjectchange dataoption datasource dataType dateLastModified dblclick deactivate decimalseparator
    default defaultfilepath defaultversion definedname delete deletefile deletefolder deletelines deliver description deselect destination dialog dialogs dialogsheets dictionary direction directprecedents dirty display
    displayalerts displayautomaticpagebreaks displayequation displayformat displayformulabar displayformulas displayfullscreen displaygridlines displayheadings displayhorizontalscrollbar displayname displaypagebreaks
    displaypasteoptions displayrsquared displayscrollbars displaystatusbar displayverticalscrollbar displayworkbooktabs displayzeros document documentelement documentproperties documents dogotostring domdocument
    domdocument60 dragbehavior drawingobjects drive driveexists drives dropbuttonclick dropdown dropdowns dropButtonStyle duplicate duedate editable editmode edittext enable enableanimations enableautofilter enablecalculation
    enablecancelkey enabled enableevents enableformatconditionscalculation enableoutlining enablepivottable enableselection endgroup entirecolumn entirerow entryid environment eof errorcheckingoptions errorbars errors evaluate
    excel exec execute executeexcel4macro executemso exists exitdesignmode expandenvironmentstrings export exportasfixedformat extend extensibility feature fetch field fields file filecopy filedialog fileexists
    fileformat filename filenames files filesearch filesystemobject fill fillacrosssheets filldown fillleft fillright fillup filters filtermode find findcontrol findfirst findformat findnext findprevious firstindex
    firstpagenumber fitlocked fittopagestall fittopageswide floatinggridlines flush focus folder folderexists folders followhyperlink font fontname fontsize fontstyle footermargin foreColor forecolor form formatconditions
    formatcondition formula formula1 formula2 formulaarray formulalocal formular1c1 formular1c1local formulahidden formulas found frame freeform freezepanes from fullname fullseriescollection functionbyindex
    getabsolutepathname getbasename getclipboarddata getcustomlistcontents getcustomlistnum getdefaultfolder getelementbyid getelementsbyclassname getelementsbyname getelementsbytagname getextensionname getfile getfilename
    getfolder getformat getfromclipboard getinspector getitemfromid getnamespace getopenfilename getparentfoldername getphonetic getrows getsaveasfilename getspecialfolder getstring gettext getwindowtext global goalseek
    grandtotals gradientfill gridlines group groupobjects groupshapes halign hasarray hasautoformat hasaxis hascustomdocumentproperties hasdatalabels hasdatatable hasformula haslegend hasmailer haspassword haspivotfields
    hasspill hastitle hasvbproject header headerfooter headermargin headerrowrange heading height help helpcontextid hidden hide hitTest horizontalalignment horizontalscroll host hpagebreaks htmlbody htmldocument hwnd
    hyperlink hyperlinks icon iconset iconsets id ignoreblank image importance import inactivelistborderVisible inboxFolder indentlevel index initialfilename initialize initialtabposition initialview innerdetail innerhtml
    innertext insert insertafter insertbefore insertindent insertlines insertfile insertshiftdirection inspector instancing intercept interactive interior international internetexplorer intersect iqueryunknown isaddin
    isinplace italic item items iteration iunknown iwebbrowser2 iribboncontrol iribbonui ifontdisp ipicturedisp justifylast key keydown keyitem keypress keys keyup label labels landscape largechange largescroll lastcell
    lastdllerror lastindex lastmodified lastpath layout leftfooter leftheader leftmargin legend legendkey length libraryPath line linefeed lines linestyle linkedcell links linksources linktocontent list listbox listboxes
    listcolumn listcolumns listcount listentry listfillrange listheaderrows listindex listobject listobjects listrow listrows listrange listwidth loadfile loadxml location locked lockreadonly longterm lookat lookin mailitem
    mailsystem mailto majorgridlines majorunit macro macrooptions macrotype makevisible margin markercolor markersize markerstyle match matchbyte matchcase matchentry matchrequired max maxchange maximum maximumscale maxiterations maxlength
    maxvalue media median memo memoryfree merge mergearea mergecells message microsoft min minimum minimumscale minorgridlines minvalue mode modeless mouse mousedown mouseicon mousemove mousepointer mouseup move moveafterreturn
    moveafterreturndirection movebefore movefile movefirst movefolder movelast movenext moveprevious msforms mso msxml2 multiline multipage multiselect multiuserediting names namelocal namespace navigate newenum newname newquerytype
    newsheet nextletter normalizedstring noticetype note numberformat numberformatlocal numberasText objects offset ole oleformat oleobject oleobjects oletype on_time onaction oncalculate ondoubleclick onentry onerror onkey
    onlink onload onrepeat onsheetactivate onsheetdeactivate ontime onundo onwindow opendatabase openforms openrecordset openschema openText opentext openxml operator optionbutton optionbuttons order organizationname
    orientation originaldata os outline outlinelevel outlook overflow page pagebreak pageindex pages pagesetup pane panes papersize parent parentgroup parameters parse password paste pasteface pastespecial path
    pathseparator pattern patterncolor patterncolorindex pattentintandshade percent phonetic phonetics picture pictures pivotcache pivotcaches pivotfield pivotfields pivotitem pivotitems pivotlayout pivotselect pivottable
    pivottables placement plotarea plotby points popup position post precedents precisionasdisplayed prefixcharacter presentation presentations present previous printarea printcommunication printer printerrors printgridlines
    printheadings printnotes printobject printout printpreview printquality printtitlecolumns printtitlerows process procedure producename productcode prompt properties protect protectcontents protectdrawingobjects
    protection protectionmode protectscenarios protectstructure protectwindows provider putinclipboard query queryclose queryselector querytable querytables quit quote range rangeselection reactivate readall readingorder readline readonly
    readonlyrecommended readpropertyvalues readystate recipients recordcount recordmacro recordset rectangle rectangles referencestyle references refersto referstolocal referstor1c1 referstorange refresh refreshall refreshdate
    refreshonfileopen refreshstyle regexp regedit registry reload remove removeall removeduplicates removeitem removepersonalinformation repaint replaceformat repeat reply replyall requery resetallpagebreaks resetcolors
    resetpositionssource resize responsetext responsebody result reverseplotorder rgbcolor ribbon rightfooter rightheader rightmargin rightoleft rollback rollbacktrans rotation route row rowheight rows rowsource run runautomacros
    runmode save saveas saveasfile savecopyas saved savelinkvalues savechanges saveworkspace scale scaleheight scalewidth scenarios schemacolor screen screenupdating scripting scroll scrollarea scrollbar scrollbars scrollcolumn
    scrollrow scrolltop sections segments selected selectedindex selecteditems selectedsheets selectednode selectnodes selectsinglenode selection selectionchange send sendmail sendtoback series seriescollection session setfocus
    setattribute setdefaulttabposition setrange setrequestheader setsourcedata settext shadow shape shaperange shapes shapestyle sheet sheetactivate sheetbeforedoubleclick sheetbeforerightclick sheetcalculate sheetchange
    sheetdeactivate sheetfollowhyperlink sheets sheetselectionchange sheetsinnewworkbook sheettable shift showalldata showautofilter showdependents showerrors showlevels showmodal showprecedents shrinktofit show showpages
    silent size skipblanks slide slides smallchange smallscroll smarttags solid sort sortfield sortfields sortkey sortmethod sorton sound source sourcedata sourcename sourcetype specialcells specialeffect specialfolders speech spill spillingtorange
    spinbutton spinner spinup spindown splitcolumn splithorizontal splitrow splitvertical sql standardheight standardwidth startrow startup startuppath startupposition state status statusbar statustext stdole strikethrough style
    styles subaddress subject submatches submit subscript subtotal subtotals sum sumif sumifs sumproduct superscript syntaxhint systemversion tables tablerange1 tablerange2 tablestyle tabindex tabkeybehavior tabratio tabs tabstop
    tabstrip tag takefocusonclick target terminate test textalign textbox textboxes textcolumns textframe textframe2 textqualifier textrange textstream textstyle textsortdescending texttocolumns themecolor thisworkbook
    thisdocument thousandsseparator threadedcomments ticklabels tickmark timevalue tintandshade title toggle togglebutton top topindex topleftcell topmargin totalstable totalsrowrange transpose traverse triplestate twips
    typelib uielement underline undo ungroup union unique unlist unmerge unprotect unprotectsharing update updatebatch updatefreezes updatelinks updateremotereferences url usage usedrange useobject userName username userform userid
    userinterfaceonly usestandardheight usestandardwidth usesystemseparators usrname valign validation value value2 values vba vbaproject vbcomponent vbcomponents vbe vbide vbproject vbprojects verb version verticalalignment verticalscroll
    view viewmode visible visiblerange vlookup hlookup xlookup wait webbrowser weight whatsthismode winhttp window windowheight windows windowstate windowwidth winscaling word wordbasic wordwrap workbook workbooks workbook_open worksheet
    worksheetfunction worksheets wraptext writeline writeblanklines writetext wscript wshshell xdate xvalues xmldocument xmlhttp xmlhttp60 zoom zoomin zoomout zorder zorderposition
    beforeclose beforesave beforeprint beforedoubleclick beforerightclick beforedelete addininstall addinuninstall afterupdate beforeupdate enter newenum pivottableupdate followhyperlink aftersave aftercalculate newchart
    kernel32 user32 gdi32 shell32 advapi32 sleep gettickcount findwindow findwindowa getwindowlong setwindowlong shellexecute shellexecutea sheet1 feuil1 thisbook feuil feuille classeur graph wb ws wks wbk rng btn cbo lbl txt frm cmd msg dlg cfg tmp idx
    num col src dst dest arr dict fso obj str lng dbl int bln var qty amt hdr ftr sht wsh app xl cht pvt tbl lst opt chk img grp mnu evt mdl cls usr calc cnt ctr init proc util utils func param params args arg ret res rec recs conn cn
    rs cmdtext qry sqlstr lastrow lastcol coll itm elem xhr mgr firstrow firstcol subdir""".casefold().split()
)
_CONSTANT = re.compile(r"(?:xl|vb|mso|ad|ol|wd|pp|fm|db|ac|tristate|cdo|xml|readystate_)[A-Z]\w*")


def is_program_word(word: str) -> bool:
    """Whether a name in the code belongs to the language or to a program, and not to the person who wrote the macro."""
    return word.casefold() in LANGUAGE or word.casefold() in OBJECTS


def is_constant(word: str) -> bool:
    """xlUp and vbYesNo look like this, and so can a name of somebody's own: dbBudget."""
    return _CONSTANT.fullmatch(word) is not None


# Programs and libraries by the names that CreateObject and Declare take.
PROGRAMS = re.compile(
    r"(?:Scripting|ADODB|ADOX|DAO|Excel|Word|Outlook|PowerPoint|Access|Publisher|OneNote|MSProject|Visio|WScript|Shell|MSXML2?|Microsoft|VBScript|InternetExplorer|WinHttp|CDO|SAPI|System|htmlfile|Forms|MSComDlg|MSForms|Schedule|SAPGUI|DOMDocument)"
    r"(?:\.\w{1,40}){0,4}",
    re.I,
)
# The same inside a longer text, like the provider of a connection.
PROGRAMS_INSIDE = re.compile(r"(?<![\w.])(?:Microsoft\.(?:ACE|Jet|XML)[\w.]{0,40}|Microsoft (?:Access|Excel|Office|Text|Outlook) (?:Driver|\d\d\.\d)(?: \([^()]{0,60}\))?|(?:Excel|Access) \d{1,2}\.\d(?: \w{3,5})?|(?:Scripting|ADODB|Excel|Word|Outlook|PowerPoint|Access|MSXML2|WScript|VBScript|Shell)\.\w{3,30}(?:\.\d{1,2}(?:\.\d)?)?)(?!\w)")
LIBRARIES = re.compile(r"(?:kernel32|user32|gdi32|shell32|advapi32|ole32|oleaut32|comdlg32|comctl32|winmm|wininet|winhttp|urlmon|ntdll|msvcrt|shlwapi|psapi|version|winspool\.drv|wsock32|ws2_32|netapi32|dwmapi|crypt32|hhctrl\.ocx|vbe7|vbe6|libc\.dylib)(?:\.dll)?", re.I)
ENVIRONMENT = frozenset(
    "allusersprofile appdata commonprogramfiles computername comspec homedrive homepath localappdata logonserver number_of_processors onedrive onedrivecommercial os path pathext processor_architecture programdata programfiles"
    " programfiles(x86) public sessionname systemdrive systemroot temp tmp userdnsdomain userdomain username userprofile windir".split()
)
# "utf-8" and "{F5}": words of a program that have a number in them.
TECHNICAL = re.compile(
    r"utf-?(?:7|8|16|32)(?:le|be)?|iso-8859-\d{1,2}|windows-125\d|us-ascii|unicode|(?:md|sha-?)\d{1,3}|tls ?1\.\d|http/\d\.\d|x(?:64|86)|win(?:32|64)|[+^%~]*(?:\{[A-Z0-9 ]{1,12}\}|\w)[+^%~]*|R\d{0,7}C\d{0,5}|[a-z]{1,3}\d", re.I
)
# Parts of a path that every computer has.
FOLDERS = frozenset(
    "users documents desktop downloads windows system32 syswow64 temp tmp appdata local roaming microsoft office program programdata public hkcu hklm hkcr hkey_current_user hkey_local_machine hkey_classes_root software currentversion explorer"
    " root cimv2 . .. ? *".split()
) | {"program files", "program files (x86)", "common files", "shell folders", "user shell folders", "xlstart", "internet explorer"}
KNOWN_FILES = frozenset("cmd.exe notepad.exe explorer.exe excel.exe winword.exe powershell.exe wscript.exe cscript.exe rundll32.exe calc.exe outlook.exe iexplore.exe personal.xlsb desktop.ini".split())
