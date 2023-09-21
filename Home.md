Welcome to the googleappscripts wiki!

function linkURL(reference) {
  var sheet = SpreadsheetApp.getActiveSheet();
  var formula = SpreadsheetApp.getActiveRange().getFormula();
  var args = formula.match(/=\w+\((.*)\)/i);
  
  if (!args || !args[1]) {
    throw new Error('Invalid function call. Please provide a valid range.');
  }

  try {
    var range = sheet.getRange(args[1]);
  } catch(e) {
    throw new Error(args[1] + ' is not a valid range');
  }
  
  var formulas = range.getRichTextValues();
  var output = [];
  
  for (var i = 0; i < formulas.length; i++) {
    var row = [];
    for (var j = 0; j < formulas[i].length; j++) {
      var url = formulas[i][j].getLinkUrl();
      row.push(url ? url : "No hyperlink");
    }
    output.push(row);
  }
  
  // If only a single cell is referenced, return just that value
  if (output.length === 1 && output[0].length === 1) {
    return output[0][0];
  }
  
  return output;
}
