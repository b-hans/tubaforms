function validateEdit (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);

    try {
        let isChanged = false;
        const errors = [];

        // get previous data
        const oldData = JSON.parse(CACHE.get('OLD_DATA'));
        const headers = JSON.parse(CACHE.get('HEADERS'));

        const oldMapped = JSON.parse(CACHE.get('OLD_MAPPED'));

        // get the input data
        const inputRange = sheet.getRange(
            ADD_INPUT.inputsStart,
            ADD_INPUT.inputRangeCol,
            ADD_INPUT.headers.length,
            1
        ).getValues().flat();

        const inputValues = {}

        for (let i=0; i<ADD_INPUT.headers.length; i++) {
            const ITEM = ADD_INPUT.headers[i];

            inputValues[ITEM] = inputRange[i];
        }

        inputValues.ID = sheet.getRange(ADD_INPUT.idInput).getValue();

        // // the matching row from master data
        // const oldData = data.find(row => row[headers.indexOf('ID')] === inputValues.ID);

        // start validating here
        for (let i=0; i<ADD_INPUT.headers.length; i++) {
            switch (ADD_INPUT.headers[i]) {

                case "Title":
                    
                    let oldTitle = oldData[headers.indexOf('Title')];
                    if (oldTitle != inputValues.Title) {
                        let allTitles = getAllTitles({sheet: sheet});
                        let indexOfOldTitle = allTitles.indexOf(oldTitle);
                        allTitles.splice(indexOfOldTitle, 1);

                        let lcAll = allTitles.map(item => item.toLowerCase());
                        if (lcAll.includes(String(inputValues.Title).trim().toLowerCase())) {
                            errors.push("Title: " + inputValues.Title + " has been used already");
                        }

                        isChanged = true;
                    }

                    break;

                case "Type":
                    let oldType = oldData[headers.indexOf('Type')];
                    if (inputValues.Type != oldType) {
                        isChanged = true;
                        if (!inputValues.Type || inputValues.Type == "Select one") {
                            errors.push("Type is required");
                        }
                        else if (inputValues.Type != "Repertoire" &&
                                 inputValues.Type != "Working" &&
                                 inputValues.Type != "Back burner"
                        ) {
                            sheet.getRange(ADD_INPUT.typeInput).setValue("Select one");
                            errors.push("Invalid type");
                        }
                    }

                    break;

                case "Tbyno":
                    let old2by = oldData[headers.indexOf('2by2bas number')];
                    if (!old2by && inputValues.Tbyno) {
                        isChanged = true;

                        if (existsInput({
                            sheet: sheet,
                            value: inputValues.Tbyno,
                            index: "2by2bas number"
                        })) {
                            errors.push("2by2bas no. '" + inputValues.Tbyno + 
                                "' exists already");
                        }
                    }
                    else if (old2by != inputValues.Tbyno) {
                        isChanged = true;
                        let tbya1row = ADD_INPUT.inputsStart + 
                            ADD_INPUT.headers.indexOf("Tbyno");
                        let ta1 = ADD_INPUT.inputRangeLet + tbya1row;
                        sheet.getRange(ta1).setValue(old2by);
                        sheet.getRange(ADD_INPUT.previousLet + tbya1row)
                            .setValue("")
                            .setBackground(NF_IN_COLOR);
                        errors.push("2by2bas No. cannot be changed");
                    }
                    break;

                case "Length":
                    let oldLength = oldData[headers.indexOf('Length')];
                    if (!oldLength && !inputValues.Length) {
                        break;
                    }
                    if (oldLength != inputValues.Length) {
                        isChanged = true;
                        if (!validateTime({time: inputValues.Length, sheet: sheet})) {
                            errors.push("Length not valid " + inputValues.Length);
                        }
                    }
                    break;

                default:
                    let tIndex = ADD_INPUT.headers.indexOf(ADD_INPUT.headers[i]);
                    let oldValue = oldMapped[tIndex];
                    let newValue = inputValues[ADD_INPUT.headers[i]];

                    if (oldValue != newValue) {
                        isChanged = true;
                    }
                    break;
            }
        }

        if (!isChanged) {
            display.setValue ("Nothing has changed");
            return false;
        }

        if (errors.length > 0) {
            let errorMessage = "Correct the following errors:";
            for (let i=0; i<errors.length; i++) {
                errorMessage += " " + (i+1) + ", " + errors[i];
            }

            display.setValue(errorMessage);
            return false;

        }

        CACHE.put ('NEW_DATA', JSON.stringify(inputValues), 7200);

        return true;
    }
    catch (error) {
        display.setValue ("Error validating edit: " + error);
        return false;
    }
}