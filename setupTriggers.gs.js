function installTriggers() {
  // Clear existing time-based triggers for this project to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'fetchFXArchive' ||
        t.getHandlerFunction() === 'fetchFXRecent') {
      ScriptApp.deleteTrigger(t);
    }
  });

  // NOTE: Triggers use the project time zone from appsscript.json (Europe/Brussels)

  // Run the full archive once per day around 07:00 Brussels time
  ScriptApp.newTrigger('fetchFXArchive')
    .timeBased()
    .atHour(7)          // minute is randomized within the hour by Apps Script
    .everyDays(1)
    .create();

  // Run recent once per day around 12:00
  ScriptApp.newTrigger('fetchFXRecent')
    .timeBased()
    .atHour(12)
    .everyDays(1)
    .create();

  // OPTIONAL: uncomment to run recent a second time around 18:00
  /*
  ScriptApp.newTrigger('fetchFXRecent')
    .timeBased()
    .atHour(18)
    .everyDays(1)
    .create();
  */
}
