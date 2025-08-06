function volunteerHours() {
  var sheet = SpreadsheetApp.openById('insert id here');
  var input = sheet.getSheetByName('Input');
  var master = sheet.getSheetByName('Master');

  var inp = input.getDataRange().getValues();

  for (var i = 0; i < inp.length; i++) {
    //var time = inp[i][2];
    var first = inp[i][0].toLowerCase().replace(/\s/g, '');
    var last = inp[i][1].toLowerCase().replace(/\s/g, '');
    //var first = inp[i][1].split(' ')[0].toLowerCase().replace(/\s/g, '');
    //var last = inp[i][1].split(' ')[1].toLowerCase().replace(/\s/g, '');

    //var hours = 1;
    var hours = inp[i][2];

    var row = findRow(master, first, last);
    //var row = findRows(master, inp[i][0])
    

    if (row !== -1) {
      var letter = 'X';
      var index = l2c(letter);
      master.getRange(row, index).setValue((master.getRange(row, index).getValue())+hours);
      highlight(input, i+1);
      Logger.log(hours);
    }
  }
}

function attendance() {
  var spreadsheet = SpreadsheetApp.openById('insert id here');
  var inputSheet = spreadsheet.getSheetByName('Input');
  var masterSheet = spreadsheet.getSheetByName('Master');

  var inputData = inputSheet.getDataRange().getValues();

  for (var i = 0; i < inputData.length; i++) {
    //var firstName = inputData[i][2].split(' ')[0].toLowerCase().replace(/\s/g, '');
    //var lastName = inputData[i][3].toLowerCase().replace(/\s/g, '');

    //var first = inputData[i][0].toLowerCase().replace(/\s/g, '');
    //var last = inputData[i][1].toLowerCase().replace(/\s/g, '');

    //Logger.log(first+last);

    var theRowThing = inputData[i][0];
    
    //var memberRow = findRow(masterSheet, first, last);
    var memberRow = findRows(masterSheet, theRowThing);
    Logger.log(memberRow);

    if (memberRow !== -1) {
      var columnLetter = 'S';
      var columnIndex = l2c(columnLetter);

      masterSheet.getRange(memberRow, columnIndex).setValue('P');

      // Highlight the row on the Input sheet
      highlight(inputSheet, i+1);
    }
  }
}

function highlight(sheet, index) {
  var range = sheet.getRange(index, 1, 1, sheet.getLastColumn());
  range.setBackground('#FFFF00');
}

function findHours(timePeriod) {
  var times = timePeriod.split(' -');
  var startTime = calcTime(times[0]);
  var endTime = calcTime(times[1]);
  var timeDiff = endTime - startTime;
  var hours = timeDiff / (1000 * 60 * 60);

  return hours;
}

function calcTime(timeString) {
  var timeArray = timeString.match(/(\d+):(\d+)(am|pm)/);
  var hours = parseInt(timeArray[1]);
  var minutes = parseInt(timeArray[2]);
  var period = timeArray[3];

  if (period === 'pm' && hours < 12) {
    hours += 12;
  }

  if (period === 'am' && hours === 12) {
    hours = 0;
  }

  return new Date(1970, 0, 1, hours, minutes).getTime();
}

function findRow(sheet, first, last) {
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][3].toLowerCase().replace(/\s/g, '') === first && data[i][4].toLowerCase().replace(/\s/g, '') === last) {
      return i + 1;
    }
  }
  return -1;
}

function findRows(sheet, sNum) {
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][2] === sNum) {
      return i + 1;
    }
  }
  return -1;
}

function l2c(letter) {
  var column = 0;
  var length = letter.length;
  for (var i = 0; i < length; i++) {
    column += (letter.charCodeAt(i) - 64) * Math.pow(26, length - i - 1);
  }
  return column;
}