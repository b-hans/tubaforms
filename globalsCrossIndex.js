const CROSSDOCNAME = "2by2bas Cross Index";


const titleParagraphStyles = {};
  titleParagraphStyles[DocumentApp.Attribute.FONT_FAMILY] = 'Comic Sans MS';
  titleParagraphStyles[DocumentApp.Attribute.FONT_SIZE] = 18;
//   titleParagraphStyles[DocumentApp.Attribute.BOLD] = true;
//   titleParagraphStyles[DocumentApp.Attribute.FOREGROUND_COLOR] = '#FF0000'; // Red color
  titleParagraphStyles[DocumentApp.Attribute.HORIZONTAL_ALIGNMENT] 
    = DocumentApp.HorizontalAlignment.LEFT; // Center align the paragraph


const tableParagraphStyles = {};
tableParagraphStyles[DocumentApp.Attribute.FONT_FAMILY] = "EB Garamond";
tableParagraphStyles[DocumentApp.Attribute.FONT_SIZE] = 12;

tableParagraphStyles[DocumentApp.Attribute.SPACING_AFTER] = 0; // No space after paragraph
tableParagraphStyles[DocumentApp.Attribute.LINE_SPACING] = 0.7;  // Single line spacing

// tableParagraphStyles[DocumentApp.Attribute.PADDING_BOTTOM] = 0; // No space after paragraph
// tableParagraphStyles[DocumentApp.Attribute.PADDING_TOP] = 1;  // Single line spacing

// tableParagraphStyles[DocumentApp.Attribute.MARGIN_BOTTOM] = 0; // No space after paragraph
// tableParagraphStyles[DocumentApp.Attribute.MARGIN_TOP] = 1;  // Single line spacing
