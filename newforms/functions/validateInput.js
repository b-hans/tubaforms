function validateInput (params) {

    const sheet = params.sheet;
    const status = params.status;
    const display = sheet.getRange(NF_DISPLAY);

    try {

        let inputRange = sheet.getRange(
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

        let errors = [];

        if (!inputValues.Title) {
            errors.push("Title is required");
        }

        if (existsInput({
            sheet: sheet, 
            value: inputValues.Title, 
            index: "Title",
        })) {
            errors.push("Title '" + inputValues.Title + "' exists already");
        }

        if (existsInput({
            sheet: sheet,
            value: inputValues.Tbyno,
            index: "2by2bas number"
        })) {

            if (inputValues.Tbyno) {
                errors.push("2by2bs no. '" + inputValues.Tbyno + "' exists already");
            }
        }

        if (inputValues.Length && !validateTime({time: inputValues.Length, sheet: sheet})) {
            errors.push("Length '" + inputValues.Length + "' is not valid");
        }

        switch (inputValues.Type) {

            case "Select one":
                errors.push("Type is required");
                break;

            case "Repertoire":
            case "Working":
            case "Back burner":
                break;

            default:
                errors.push("Invalid type: " + inputValues.Type);
                break;
        }

        if (errors.length < 1) {
            return true;
        }

        let message = "Correct the following errors";
        for (let i=0; i<errors.length; i++) {
            message += ", " + (i+1) + ": " + errors[i];
        }


        display.setValue (message);

        return false;
    }
    catch (error) {
        display.setValue ("Problem in validation: " + error);
        return false;
        
    }
}