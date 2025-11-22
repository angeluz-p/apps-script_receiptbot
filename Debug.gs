/**
 * Debug function to check Gmail setup (ENHANCED)
 */
function debugGmailSetup() {
  console.log('=== Gmail Debug Information ===');
  
  // Check if labels exist
  const mainLabel = GmailApp.getUserLabelByName(CONFIG.EMAIL_LABEL);
  const processedLabel = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
  
  console.log(`Main label "${CONFIG.EMAIL_LABEL}" exists: ${!!mainLabel}`);
  console.log(`Processed label "${CONFIG.PROCESSED_LABEL}" exists: ${!!processedLabel}`);
  
  // Check Drive folder
  try {
    const driveFolder = getOrCreateDriveFolder();
    console.log(`Drive folder "${CONFIG.DRIVE_FOLDER_NAME}" exists: Yes`);
    console.log(`Drive folder URL: ${driveFolder.getUrl()}`);
  } catch (error) {
    console.log(`Drive folder "${CONFIG.DRIVE_FOLDER_NAME}" exists: No`);
  }
  
  // Show configuration
  console.log(`Auto-labeling enabled: ${CONFIG.AUTO_LABEL_ENABLED}`);
  console.log(`Subject keywords: ${CONFIG.SUBJECT_KEYWORDS.join(', ')}`);
  
  if (mainLabel) {
    const threads = mainLabel.getThreads();
    console.log(`Found ${threads.length} threads with "${CONFIG.EMAIL_LABEL}" label`);
    
    for (let i = 0; i < Math.min(threads.length, 5); i++) {
      const thread = threads[i];
      const messages = thread.getMessages();
      console.log(`\nThread ${i + 1}: "${thread.getFirstMessageSubject()}"`);
      console.log(`  Messages: ${messages.length}`);
      
      for (let j = 0; j < messages.length; j++) {
        const message = messages[j];
        const attachments = message.getAttachments();
        console.log(`  Message ${j + 1}: "${message.getSubject()}"`);
        console.log(`    Attachments: ${attachments.length}`);
        
        for (let k = 0; k < attachments.length; k++) {
          const attachment = attachments[k];
          console.log(`      - ${attachment.getName()} (${attachment.getContentType()})`);
        }
        
        // Check if already processed
        const isProcessed = hasLabel(message, CONFIG.PROCESSED_LABEL);
        console.log(`    Already processed: ${isProcessed}`);
      }
    }
  }
  
  console.log('=== End Gmail Debug ===');
}

/**
 * Test function to verify API key works
 */
function testGeminiAPI() {
  console.log('Testing Gemini API key...');
  
  if (!CONFIG.GEMINI_API_KEY || CONFIG.GEMINI_API_KEY === 'YOUR_GEMINI_API_KEY_HERE') {
    console.error('❌ Please configure your Gemini API key first');
    return false;
  }
  
  try {
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-1.5-flash:generateContent?key=${CONFIG.GEMINI_API_KEY}`;
    
    const requestBody = {
      contents: [{
        parts: [{
          text: "Hello, this is a test. Please respond with 'API key is working!'"
        }]
      }]
    };
    
    const options = {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    };
    
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    
    if (responseCode === 200) {
      console.log('✅ Gemini API key is working!');
      const responseData = JSON.parse(response.getContentText());
      console.log('Response:', responseData.candidates[0].content.parts[0].text);
      return true;
    } else {
      console.error('❌ API Error:', response.getContentText());
      return false;
    }
    
  } catch (error) {
    console.error('❌ Error testing API:', error);
    return false;
  }
}

/**
 * Test function to verify setup (ENHANCED)
 */
function testSetup() {
  console.log('Testing configuration...');
  
  // Test API key
  if (!testGeminiAPI()) {
    return false;
  }
  
  // Test Sheet ID
  if (!CONFIG.SHEET_ID || CONFIG.SHEET_ID === 'YOUR_GOOGLE_SHEET_ID_HERE') {
    console.error('❌ Google Sheet ID not configured');
    return false;
  }
  
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SHEET_ID);
    console.log('✅ Google Sheet accessible');
  } catch (error) {
    console.error('❌ Cannot access Google Sheet:', error);
    return false;
  }
  
  // Test Gmail labels
  const label = GmailApp.getUserLabelByName(CONFIG.EMAIL_LABEL);
  if (!label) {
    console.error(`❌ Gmail label "${CONFIG.EMAIL_LABEL}" not found`);
    return false;
  }
  console.log('✅ Gmail label found');
  
  // Test Google Drive access
  try {
    const folder = getOrCreateDriveFolder();
    console.log('✅ Google Drive folder accessible');
  } catch (error) {
    console.error('❌ Cannot access Google Drive:', error);
    return false;
  }
  
  console.log('✅ Setup test completed successfully');
  return true;
}

/**
 * Manual function to run auto-labeling only
 */
function runAutoLabelingOnly() {
  autoLabelReceiptEmails();
}

/**
 * Function to list current configuration
 */
function showCurrentConfig() {
  console.log('=== Current Receipt Scanner Configuration ===');
  console.log(`Email Label: ${CONFIG.EMAIL_LABEL}`);
  console.log(`Processed Label: ${CONFIG.PROCESSED_LABEL}`);
  console.log(`Drive Folder: ${CONFIG.DRIVE_FOLDER_NAME}`);
  console.log(`Auto-labeling: ${CONFIG.AUTO_LABEL_ENABLED ? 'Enabled' : 'Disabled'}`);
  console.log(`Case Sensitive: ${CONFIG.CASE_SENSITIVE ? 'Yes' : 'No'}`);
  console.log(`Subject Keywords:`);
  CONFIG.SUBJECT_KEYWORDS.forEach((keyword, index) => {
    console.log(`  ${index + 1}. "${keyword}"`);
  });
  console.log('=== End Configuration ===');
}

/**
 * Function to analyze accuracy patterns in existing data
 */
function analyzeAccuracyPatterns() {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SHEET_ID).getActiveSheet();
    const lastRow = sheet.getLastRow();
    
    if (lastRow <= 1) {
      console.log('No data to analyze');
      return;
    }
    
    // Get accuracy column (now column 8)
    const accuracyRange = sheet.getRange(2, 8, lastRow - 1, 1);
    const accuracyValues = accuracyRange.getValues().flat();
    
    // Analyze patterns
    const accuracyStats = {
      total: accuracyValues.length,
      exactly95: accuracyValues.filter(val => val === 95).length,
      above90: accuracyValues.filter(val => val > 90).length,
      below80: accuracyValues.filter(val => val < 80).length,
      unique: [...new Set(accuracyValues)].sort((a, b) => b - a)
    };
    
    console.log('=== Accuracy Analysis ===');
    console.log(`Total records: ${accuracyStats.total}`);
    console.log(`Exactly 95%: ${accuracyStats.exactly95} (${(accuracyStats.exactly95/accuracyStats.total*100).toFixed(1)}%)`);
    console.log(`Above 90%: ${accuracyStats.above90} (${(accuracyStats.above90/accuracyStats.total*100).toFixed(1)}%)`);
    console.log(`Below 80%: ${accuracyStats.below80} (${(accuracyStats.below80/accuracyStats.total*100).toFixed(1)}%)`);
    console.log(`Unique accuracy values: ${accuracyStats.unique.join(', ')}`);
    
    if (accuracyStats.exactly95 / accuracyStats.total > 0.8) {
      console.log('⚠️  WARNING: High frequency of exactly 95% suggests AI may not be honestly assessing accuracy');
    }
    
  } catch (error) {
    console.error('Error analyzing accuracy patterns:', error);
  }
}