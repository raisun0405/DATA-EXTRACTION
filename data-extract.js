// ==========================================
//      HISTORICAL DATA EXTRACTOR (DEEP MINE & SAFE)
// ==========================================

var SHEET_ID = '181YQErPs9PCGKo1HaNq-akW356UDYRiA925jSS0QNuQ'; 

function extractHistoricalEmails() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName('Leads');
  
  // 1. MEMORIZE EXISTING DATA (Prevent Duplicates)
  var data = sheet.getDataRange().getValues();
  var existingSignatures = new Set();
  
  // We create a unique "Fingerprint" for every row we already have.
  // Format: "email_campaign" (e.g., "john@gmail.com_IMCAS")
  if (data.length > 1) {
    for (var i = 1; i < data.length; i++) {
      var rowEmail = data[i][2].toString().trim(); // Col C
      var rowCampaign = data[i][9].toString().trim(); // Col J
      if (rowEmail && rowCampaign) {
        existingSignatures.add(rowEmail + "_" + rowCampaign); 
      }
    }
  }
  
  Logger.log("Database has " + existingSignatures.size + " unique entries.");
  
  // 2. SEARCH GMAIL (Always start from 0 to find hidden messages)
  // We cannot use row count for offset because Rows != Threads.
  var query = 'subject:"Registration From"'; 
  
  // Use a Property Service to track where we left off (Thread Index)
  // This persists between runs so we don't scan Thread #1 fifty times.
  var scriptProperties = PropertiesService.getScriptProperties();
  var startOffset = parseInt(scriptProperties.getProperty('THREAD_OFFSET')) || 0;
  
  Logger.log("Resuming search from Thread #" + startOffset + "...");
  
  var threads = GmailApp.search(query, startOffset, 50); // Batch 50
  var newCount = 0;
  var skippedCount = 0;

  for (var i = 0; i < threads.length; i++) {
    var thread = threads[i];
    var threadId = thread.getId();
    
    // 3. DEEP DIVE: Get ALL messages in the thread
    var messages = thread.getMessages(); 
    
    for (var m = 0; m < messages.length; m++) {
      var message = messages[m];
      var body = message.getPlainBody(); 
      var subject = message.getSubject();
      
      // A. Extract Campaign
      var campaignName = "Unknown";
      var subjectMatch = subject.match(/Registration From\s+(.*?)\s+\d{4}/i);
      if (subjectMatch && subjectMatch[1]) {
        campaignName = subjectMatch[1].trim(); 
      } else {
        var simpleMatch = subject.match(/Registration From\s+(.*)/i);
        if (simpleMatch) campaignName = simpleMatch[1].trim();
      }
      
      // B. Extract Email
      var emailMatch = body.match(/\*?Email\*?\s*:\s*<?\s*([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})\s*>?/i);
      var extractedEmail = emailMatch ? emailMatch[1].trim() : "";
      
      // C. CHECK DUPLICATE
      var currentSignature = extractedEmail + "_" + campaignName;
      
      if (extractedEmail && existingSignatures.has(currentSignature)) {
        skippedCount++;
        continue; // We already have this specific person for this campaign
      }

      // D. Extract Rest of Data (Only if it's new)
      if (extractedEmail) {
        var receivedDate = message.getDate();
        var nameMatch = body.match(/\*?Name\*?\s*:\s*(.*)/i);
        var contactMatch = body.match(/\*?Contact Number\*?\s*:\s*(.*)/i);
        var occupationMatch = body.match(/\*?Occupation\*?\s*:\s*(.*)/i);
        var countryMatch = body.match(/\*?Country\*?\s*:\s*(.*)/i);
        var delegatesMatch = body.match(/\*?No of Delegates\*?\s*:\s*(.*)/i);
        var addressMatch = body.match(/\*?Address\*?\s*:\s*(.*)/i);
        var ipMatch = body.match(/\*?IP Address\*?\s*:\s*(.*)/i);

        sheet.appendRow([
          receivedDate,
          nameMatch ? nameMatch[1].trim() : "",
          extractedEmail,
          contactMatch ? contactMatch[1].trim() : "",
          occupationMatch ? occupationMatch[1].trim() : "",
          countryMatch ? countryMatch[1].trim() : "",
          delegatesMatch ? delegatesMatch[1].trim() : "",
          addressMatch ? addressMatch[1].trim() : "",
          ipMatch ? ipMatch[1].trim() : "",
          campaignName, 
          threadId,     
          "Imported",   
          new Date()    
        ]);
        
        // Add to memory so we don't save duplicates in the same batch
        existingSignatures.add(currentSignature);
        newCount++;
      }
    }
  }
  
  // 4. UPDATE OFFSET FOR NEXT RUN
  if (threads.length > 0) {
    var nextOffset = startOffset + threads.length;
    scriptProperties.setProperty('THREAD_OFFSET', nextOffset.toString());
    Logger.log("--- BATCH FINISHED ---");
    Logger.log("New Messages Saved: " + newCount);
    Logger.log("Duplicates Skipped: " + skippedCount);
    Logger.log("Next run will start at Thread #" + nextOffset);
    Logger.log("⚠️ PLEASE RUN AGAIN.");
  } else {
    Logger.log("✅ DONE. Reached end of mailbox.");
    // Reset offset for future use
    scriptProperties.deleteProperty('THREAD_OFFSET');
  }
}