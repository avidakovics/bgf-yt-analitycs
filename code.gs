function updateSubscribers() {
  // Triggerable query for BGF YT channels subscribers stat
  // This script updates this Google sheet: https://docs.google.com/spreadsheets/d/${sheetId}

  const sheetId = "YOUR_SHEET_ID";
  // const sheetName = getUniqueSheetName(); // YYYY.MM.DD.HHMM
  const sheetName = getFormattedDate(); // YYYY.MM.DD
  const sheet = SpreadsheetApp.openById(sheetId).insertSheet(sheetName, 0);
  const apiKey = "YOUR_API_KEY";
  const channels = ["BrunoGroeningOrg", "BrunoGroeningOrgEN", "BrunoGroeningOrgFR", "BrunoGroeningOrgRU", "BrunoGroeningOrgIT", "BrunoGroeningOrgES", "BrunoGroeningOrgPL", "BrunoGroeningOrgHU", "BrunoGroeningOrgCS", "BrunoGroeningOrgHR", "BrunoGroeningOrgVI", "BrunoGroeningOrgJA", "BrunoGroeningOrgSL", "BrunoGroeningOrgNL", "BrunoGroeningOrgSR", "BrunoGroeningOrgBG", "BrunoGroeningOrgMN", "BrunoGroeningOrgRO", "BrunoGroeningOrgSK", "BrunoGroeningOrgTR", "BrunoGroeningOrgSV", "BrunoGroeningOrgFI", "BrunoGroeningOrgAR", "BrunoGroeningOrgAF", "BrunoGroeningOrgDA", "BrunoGroeningOrgBHS", "BrunoGroeningOrgKA", "BrunoGroeningOrgPT", "BrunoGroeningOrgNO", "BrunoGroeningOrgKO", "BrunoGroeningOrgSQ", "BrunoGroeningOrgHE", "BrunoGroeningOrgMK"];

  sheet.getRange(1, 1).setValue("Channel");
  sheet.getRange(1, 2).setValue("Date");
  sheet.getRange(1, 3).setValue("Subscriber");
  sheet.getRange(1, 4).setValue("View count");
  sheet.getRange(1, 5).setValue("Video count");

  for (var i = 0; i < channels.length; i++) {
    var url = `https://www.googleapis.com/youtube/v3/channels?part=statistics&forHandle=${channels[i]}&key=${apiKey}`;
    var response = UrlFetchApp.fetch(url);
    var data = JSON.parse(response.getContentText());
    if (data.items && data.items.length > 0) {
      var subscribers = data.items[0].statistics.subscriberCount;
      sheet.getRange(i + 2, 1).setValue(channels[i]);  // Update the channelname column
      sheet.getRange(i + 2, 2).setValue(new Date());  // Update timestamp
      sheet.getRange(i + 2, 3).setValue(subscribers);  // Update the subscriber count column
      sheet.getRange(i + 2, 4).setValue(data.items[0].statistics.viewCount);  // Update view count column
      sheet.getRange(i + 2, 5).setValue(data.items[0].statistics.videoCount);  // Update video count column
    }
  }
}

function getFormattedDate() {
  const date = new Date();
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');

  return `${year}.${month}.${day}`;
}

function conditionalRunEvery3Weeks() { // run this manually once
  const props = PropertiesService.getScriptProperties();
  const lastRun = props.getProperty('lastRunDate');
  const today = new Date();
  const startDay = Date(today.getTime() - 9 * (1000 * 60 * 60 * 24)); // if the start date is not today

  if (lastRun) {
    const lastRunDate = new Date(lastRun);
    const diffDays = Math.floor((today - lastRunDate) / (1000 * 60 * 60 * 24));

    if (diffDays >= 21) {
      updateSubscribers(); // Your core task here
      props.setProperty('lastRunDate', today.toISOString());
      Logger.log('Ran task at: ' + today.toDateString());
    } else {
      Logger.log(`Skipped: Only ${diffDays} days since last run.`);
    }
  } else {
    // If no record, do the task and save today as the first run
    updateSubscribers();
    props.setProperty('lastRunDate', today.toISOString());
    Logger.log('Initial run complete on: ' + today.toDateString());
  }
}
