function customSort (params) {

    const scores = params.array;
    const type = params.type;

    let sortCol;

    if (type == "pdf") {
        sortCol = 3;
    }
    else {
        sortCol = 2;
    }

    let lastCol = scores[0].length;

    const order = PARTS_DATA.sortOrder;

    const mapped = scores.map (row => [...row, order.indexOf(row[sortCol])]);

    mapped.sort((a, b) => a[lastCol] - b[lastCol]);

    console.log (mapped);

    return mapped.map(row => row.slice(0, -1));

}