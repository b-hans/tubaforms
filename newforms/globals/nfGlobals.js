const CACHE = CacheService.getDocumentCache();
const FORM_ID = '1J1IwyW2SHDPgA6yb7nCw_NFcLiHev533mcpnEdJjjd4'
// const ss = SpreadsheetApp.openById(FORM_ID);

// setlist document ids, etc.
const BLANK_IMAGE_ID = "1NLy2nz_BBGoCODldkg8bPaF2djgTM_NCZtEaWFFBsLY";
const SETLISTS_FOLDER_ID = "18vZYH2lofBdVG31VK6rDcV6tTkf9LNZl";


const DOCS_FOLDER_ID = '100mv4GUBNwLnRuGpxoK5x9IA1eeSVvV1';

const MASTER = "Master";
const TYPES = "Types";

const NF_TITLE_RANGE = "C3:G4";

const NF_OUTSIDE_RANGE = "A1:I31";
const NF_INSIDE_RANGE = "C3:G29";
const NF_INSIDE_TWO = "B2:H30";

const NF_OUTSIDE_WIDTH = 21;

const NF_MENU1_LABEL = "C6";
const NF_MENU1_DROPDOWN = "D6";

const NF_TITLE_SEARCH_LABEL = "E6";
const NF_TITLE_SEARCH_INPUT = "F6:G6";
const NF_TITLE_IN = "F6";

const NF_DISPLAY_MERGE = "C26:G27";
const NF_DISPLAY = "C26";

const NF_DISPLAY_BACK = "#f4cccc";
const NF_DISPLAY_FRONT = "#980000";
const NF_DISPLAY_FONT = "Trebuchet MS";

const NF_OUT_COLOR = "#666666";
const NF_IN_COLOR = "#f3f3f3";

const NF_FONT_DEFAULT = {
    family:     "Georgia",
    size:       10,
    color:      'black',
    halign:     'left',
    valign:     'top'
}

const NF_TITLE_FONT = {
    family:     "Comic Sans MS",
    size:       20,
    color:      "#1c4587",
    halign:     "center",
    valign:     "middle"
}

// add title
const ADD_INPUT = {
    labels:         [
                        ["Title: "],
                        ["Type: "],
                        ["2by2bs no: "],
                        ["Composer last: "],
                        ["Composer first: "],
                        ["Arranger Last: "],
                        ["Arranger first: "],
                        ["Length: "],
                        ["Tempo: "],
                        ["Date: "],
                        ["Notes: "],
                    ],
    headers:        [
                        "Title",
                        "Type",
                        "Tbyno",
                        "cLast",
                        "cFirst",
                        "aLast",
                        "aFirst",
                        "Length",
                        "Tempo",
                        "Date",
                        "Notes"
                    ],
    rangeA1:        "C8:C18",
    inputsA1:       "D8:D18",
    inputRangeLet:  "D",
    inputRangeCol:  4,
    labelsRangeLet: "C",
    previousLet:    "E",
    inputRangeNums: [1, 1, 1, 1, 1, 1, 1, 1, 1, 1, 6],
    inputsStart:    8,
    idLabel:        "F6",
    idLabelText:    "Id: ",
    idInput:        "G6",
    typeInput:      "D9",
    clearInput:     "C6:G24",
    clearPrevRange: "E8:E18",
    titleInput:     "D8",
}

/**
 * const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
 */
const MASTER_DATA = {
    sheetName:      "Master",
    dataStartRow:   4,
    headerRow:      3,
    idColumnRange:  "D:D",
    scoresSheet:    "Scores",
    ssId:           "19OnohNUnoyed0Ky1WSY0mDg2xnK5GVuweNCgAPTGm24",
    docsSheet:      "Part documents",
}

const RESPONSE_RANGE = "C29";
const PARTS_DATA = {
    label:          "F8",
    labelText:      "Parts (pdf): ",
    docLabel:       "F15",
    docText:        "Parts (docs): ",
    pdfBackground:  "#F8EACB",
    docBackground:  "#EAD5BD",
    pdfRange:       "G8:G13",
    docRange:       "G15:G20",
    sortOrder:      [
                        "Euph1",
                        "Euph2",
                        "Tuba1",
                        "Tuba2",
                        "Combo score",
                        "Full score"
                    ],
    pdfStartLine:   8,
    pdfDocColLet:   "G",
    pdfDocColNum:   7,
    docsSheet:      "Part documents",
    docsStartLine:  15,
    formClear:      "C9:E24",
    partsLabel:     "C10",
    partsLabelText: "Parts: ",
    partsDropdown:  "D10",
    uploadActions:  ['Actions', 'Return'],
    makeDocActions: ['Actions', 'Create the document', 'Return'],
    pdfDriveId:     '1a4U7WGnbVrocBhY96FmEaR7VWFBo6c66',
    instRange:      'C12:E18',
}

const SETLIST_DATA = {
    displayMerge:           "C8:G9",
    display:                "C8",
    setlistsLabel:          "E6",
    setlistsLableText:      "Setlists: ",
    setlistsInput:          "F6:G6",
    setlistBreakTitle:      "F6:G6",
    setlistSheetName:       "Setlists",
    actions:                [
                                'Actions',
                                'Add a setlist',
                                'Songs'
                            ],
    setlistTitleDropdown:   "F6",
    setlistIdLabel:         "F6",
    setlistIdLabelText:     "Setlist id: ",
    setlistIdInput:         "G6",
    titleLabel:             "C16",
    titleLabelText:         "Setlist title: ",
    titleInput:             "D16",
    partsBox:               "F11:G16",
    partsLabel:             "F11",
    partsLabelText:         "Parts: ",
    partsStart:             11,
    partsCol:               "G",
    partsColNum:            7,
    editActions:            [
                                'Actions',
                                'Submit edit',
                                'Show checked only',
                                'Delete this setlist',
                                'Print setlist',
                                'Return'        
                            ],
    otherEditActions:       [
                                'Actions',
                                'Submit edit',
                                'Show all',
                                'Delete this setlist',
                                'Print setlist',
                                'Return'
                            ],                            
    color1:                 '#FDE2E4',
    color2:                 '#FFF1E6',
    headerRow:              18,
    checkboxColNum:         3,  
    rightRange:             "A18:B31",
    leftRange:              "H18:I31",
    bottomBorder:           "A31:I31",
    aboveBottom:            "B30:H30",
    leftLeft:               "A18:A31",
    rightLeft:              "B18:B31",
    rightRight:             "I18:I31",
    leftRight:              "H18:H31",
    bottomDoubleBorder:     "C30:G30",
    songHeaderRange:        "C18:G18",
    setlistResponse:        "C11",
    setlistDocsSheetName:   "Setlist documents",
    setlistPdfsSheetName:   "Setlist pdfs",
    partsDropdownLabel:     "C13",
    partsDropdownInput:     "D13",
    partsDdLabelText:       "Parts: ",
    printPartActions:       ['Actions', 'Write part', 'Return'],

}

