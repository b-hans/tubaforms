function inchesToPoints(inches) {
  if (typeof inches !== 'number') {
    throw new Error("Input must be a number.");
  }
  return inches * 72;
}

const HALF_INCH_IN_POINTS = inchesToPoints(0.5);

// DOCUMENT STYLES
const DOCUMENT_STYLE = {};
DOCUMENT_STYLE[DocumentApp.Attribute.MARGIN_TOP] = HALF_INCH_IN_POINTS;
DOCUMENT_STYLE[DocumentApp.Attribute.MARGIN_LEFT] = HALF_INCH_IN_POINTS;
DOCUMENT_STYLE[DocumentApp.Attribute.MARGIN_RIGHT] = HALF_INCH_IN_POINTS;
DOCUMENT_STYLE[DocumentApp.Attribute.MARGIN_BOTTOM] = HALF_INCH_IN_POINTS;
