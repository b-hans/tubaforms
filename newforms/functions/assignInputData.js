function assignInputData (params) {

    const sheet = params.sheet;
    const display = sheet.getRange(NF_DISPLAY);

    try {
        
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

        return inputValues;
        
    }
    catch (error) {
        display.setValue ("Error assign input: " + error);
        return false;
    }




}