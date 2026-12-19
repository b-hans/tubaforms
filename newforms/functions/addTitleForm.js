function addTitleForm (params) {

    const sheet = params.sheet;
    const type = params.type;

    const display = sheet.getRange(NF_DISPLAY);

    try {

        let editTitle;

        if (type == "edit") {
            editTitle = sheet.getRange(NF_TITLE_IN).getValue();
        }

        display.setValue ("Working....");

        // get the master and the types sheet
        const ss = SpreadsheetApp.openById(MASTER_DATA.ssId);
        const master = ss.getSheetByName(MASTER);
        const types = ss.getSheetByName(TYPES)

        // clear the title search range if exists
        const titleSearchRange = sheet.getRange(NF_TITLE_SEARCH_INPUT);
        Utils.clearRange(titleSearchRange);
        titleSearchRange.setBackground(NF_IN_COLOR);

        sheet.getRange(NF_TITLE_SEARCH_LABEL).setValue("");

        // setting the input labels
        let labelRange = sheet.getRange(ADD_INPUT.rangeA1);
        labelRange.setValues(ADD_INPUT.labels);
        labelRange.setHorizontalAlignment('right');

        let currentRow = ADD_INPUT.inputsStart;
        for (let i=0; i<ADD_INPUT.inputRangeNums.length; i++) {
            let workingRange = sheet.getRange(
                currentRow,
                ADD_INPUT.inputRangeCol,
                ADD_INPUT.inputRangeNums[i],
                1
            );

            workingRange.merge().setBackground('white')
                .setHorizontalAlignment('left')
                .setVerticalAlignment('top')
                .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);

            currentRow = currentRow + ADD_INPUT.inputRangeNums[i];

        }

        // get the types for the type dropdown input
        const typesValues = types.getRange(1, 1, types.getLastRow()).getValues().flat()
            .filter(item => item !== "" && item !== null && item != undefined);
        typesValues.shift();
        typesValues.unshift("Select one");

        const typesRange = sheet.getRange(
            ADD_INPUT.inputsStart + ADD_INPUT.headers.indexOf('Type'),
            ADD_INPUT.inputRangeCol,
            1,
            1
        ).setDataValidation(Utils.myGetDataValidation({
            list: typesValues
        })).setValue("Select one");

        // set the actions
        const actionsRange = sheet.getRange(NF_MENU1_DROPDOWN)
            .setDataValidation(Utils.myGetDataValidation({
                list: ['Actions', 'Submit add', 'Cancel add']
            })).setValue('Actions').activate();

        // set the title_id here
        sheet.getRange(ADD_INPUT.idLabel)
            .setValue(ADD_INPUT.idLabelText)
            .setHorizontalAlignment('right');

        const idInput = sheet.getRange(ADD_INPUT.idInput)
            .setBackground('white')
            .setHorizontalAlignment('center')
            .setNumberFormat("@");

        Utils.myBorders({
            range:  idInput,
            color:  'black',
            type:   'SINGLE',
        });

        // add new if add
        if (type == 'add') {
            const pieceId = getNextId({sheet: sheet});
            idInput.setValue(String(pieceId));

            CACHE.put('STATUS', 'ADD_PIECE', 7200);
        }
        // populate with the data
        else if (type == 'edit') {
            CACHE.put('STATUS', 'EDIT_PIECE', 7200);
            addEditForm({sheet: sheet});
            return populateForm ({sheet: sheet, title: editTitle});
        }
        else if (type == 'previous') {
            CACHE.put('STATUS', 'EDIT_PIECE', 7200);
            addEditForm({sheet: sheet});
            return populateForm ({sheet: sheet, title: null});
        }

        display.setValue ("Ready!");
        return true;
    }
    catch (error) {
        display.setValue ("Error getting add title form: " + error);
        return false;
    }
}