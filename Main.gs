// Enhanced Receipt Scanner using Google Apps Script and Gemini AI
// This script processes voucher images/PDFs from Gmail and saves data to Google Sheets
// Email subject filtering and Google Drive storage

// Configuration - UPDATE THESE VALUES
const CONFIG = {
  GEMINI_API_KEY: 'enter_gemini_api', // Get from Google AI Studio
  SHEET_ID: 'enter_sheet_id', // Get from Google Sheets URL
  EMAIL_LABEL: 'Receipts', // Gmail label to monitor (create this label)
  PROCESSED_LABEL: 'Receipts/Processed', // Label for processed emails
  
  // Google Drive folder for storing receipts
  DRIVE_FOLDER_NAME: 'Voucher Images', // Folder name in Google Drive
  
  // Email subject filtering keywords
  SUBJECT_KEYWORDS: [
    'test voucher receipt',
    'test scanned receipt',
  ],
  
  // Auto-label emails based on subject
  AUTO_LABEL_ENABLED: true, // Set to false to disable auto-labeling
  CASE_SENSITIVE: false // Set to true for case-sensitive keyword matching
};

/**
 * Convert number to words for Philippine Peso
 */
function numberToWords(amount) {
  if (amount === 0) return "Zero Pesos";
  
  const ones = [
    "", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine",
    "Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen",
    "Seventeen", "Eighteen", "Nineteen"
  ];
  
  const tens = [
    "", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"
  ];
  
  const scales = ["", "Thousand", "Million", "Billion"];
  
  function convertHundreds(num) {
    let result = "";
    
    if (num >= 100) {
      result += ones[Math.floor(num / 100)] + " Hundred ";
      num %= 100;
    }
    
    if (num >= 20) {
      result += tens[Math.floor(num / 10)] + " ";
      num %= 10;
    }
    
    if (num > 0) {
      result += ones[num] + " ";
    }
    
    return result;
  }
  
  // Split into peso and centavo parts
  const parts = amount.toString().split('.');
  const pesos = parseInt(parts[0]) || 0;
  const centavos = parts[1] ? parseInt((parts[1] + '00').substr(0, 2)) : 0;
  
  let result = "";
  
  if (pesos > 0) {
    let pesoNum = pesos;
    let scaleIndex = 0;
    let pesoWords = "";
    
    while (pesoNum > 0) {
      const chunk = pesoNum % 1000;
      if (chunk > 0) {
        const chunkWords = convertHundreds(chunk);
        pesoWords = chunkWords + scales[scaleIndex] + " " + pesoWords;
      }
      pesoNum = Math.floor(pesoNum / 1000);
      scaleIndex++;
    }
    
    result += pesoWords.trim() + (pesos === 1 ? " Peso" : " Pesos");
  }
  
  if (centavos > 0) {
    if (result) result += " and ";
    const centavoWords = convertHundreds(centavos);
    result += centavoWords.trim() + (centavos === 1 ? " Centavo" : " Centavos");
  }
  
  return result || "Zero Pesos";
}

/**
 * Auto-label emails based on subject keywords
 * Run this function to automatically apply the receipt label to emails
 */
function autoLabelReceiptEmails() {
  if (!CONFIG.AUTO_LABEL_ENABLED) {
    console.log('Auto-labeling is disabled in configuration');
    return;
  }
  
  try {
    console.log('Starting auto-labeling process...');
    
    // Get or create the receipt label
    let receiptLabel = GmailApp.getUserLabelByName(CONFIG.EMAIL_LABEL);
    if (!receiptLabel) {
      receiptLabel = GmailApp.createLabel(CONFIG.EMAIL_LABEL);
      console.log(`Created label: ${CONFIG.EMAIL_LABEL}`);
    }
    
    // Search for emails in inbox (you can modify this search)
    const searchQuery = 'in:inbox -label:' + CONFIG.EMAIL_LABEL;
    const threads = GmailApp.search(searchQuery, 0, 50); // Check last 50 threads
    
    let labeledCount = 0;
    
    for (const thread of threads) {
      const messages = thread.getMessages();
      
      for (const message of messages) {
        const subject = CONFIG.CASE_SENSITIVE ? 
          message.getSubject() : 
          message.getSubject().toLowerCase();
        
        // Check if subject contains any of the keywords
        const containsKeyword = CONFIG.SUBJECT_KEYWORDS.some(keyword => {
          const searchKeyword = CONFIG.CASE_SENSITIVE ? keyword : keyword.toLowerCase();
          return subject.includes(searchKeyword);
        });
        
        if (containsKeyword) {
          thread.addLabel(receiptLabel);
          labeledCount++;
          console.log(`Auto-labeled email: "${message.getSubject()}"`);
          break; // Only need to label the thread once
        }
      }
    }
    
    console.log(`Auto-labeling completed. Labeled ${labeledCount} emails.`);
    
  } catch (error) {
    console.error('Error in auto-labeling:', error);
  }
}

/**
 * Create or get Google Drive folder for receipts
 */
function getOrCreateDriveFolder() {
  try {
    // Check if folder already exists
    const folders = DriveApp.getFoldersByName(CONFIG.DRIVE_FOLDER_NAME);
    
    if (folders.hasNext()) {
      const folder = folders.next();
      console.log(`Using existing Drive folder: ${CONFIG.DRIVE_FOLDER_NAME}`);
      return folder;
    } else {
      // Create new folder
      const folder = DriveApp.createFolder(CONFIG.DRIVE_FOLDER_NAME);
      console.log(`Created new Drive folder: ${CONFIG.DRIVE_FOLDER_NAME}`);
      return folder;
    }
  } catch (error) {
    console.error('Error creating/accessing Drive folder:', error);
    throw error;
  }
}

/**
 * Get file extension from MIME type
 */
function getFileExtension(mimeType) {
  const extensions = {
    'image/jpeg': '.jpg',
    'image/jpg': '.jpg',
    'image/png': '.png',
    'image/gif': '.gif',
    'image/bmp': '.bmp',
    'image/webp': '.webp',
    'image/tiff': '.tiff',
    'application/pdf': '.pdf'
  };
  
  return extensions[mimeType] || '.file';
}

/**
 * Save receipt to Google Drive with specific naming format (keep original file type)
 */
function saveReceiptToDrive(attachment, receiptData, timestamp) {
  try {
    const folder = getOrCreateDriveFolder();
    
    // Get original file extension
    const contentType = attachment.getContentType();
    const fileExtension = getFileExtension(contentType);
    
    // Create filename: YYYY-MM-DD-Payee-TotalAmount.ext (keep original extension)
    const dateStr = Utilities.formatDate(timestamp, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const payee = (receiptData.payee || 'Unknown').replace(/\s+/g, '').replace(/[^a-zA-Z0-9]/g, '');
    const totalAmount = receiptData.total_amount || 0;
    const fileName = `${dateStr}-${payee}-${totalAmount}${fileExtension}`;
    
    // Keep original file format
    let blob = attachment.copyBlob();
    blob.setName(fileName);
    
    // Save file to Drive
    const file = folder.createFile(blob);
    
    // Make file viewable by anyone with the link (optional)
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    console.log(`Saved receipt to Drive: ${fileName} (${contentType})`);
    
    return {
      fileId: file.getId(),
      fileName: fileName,
      fileUrl: file.getUrl(),
      viewUrl: `https://drive.google.com/file/d/${file.getId()}/view`
    };
    
  } catch (error) {
    console.error('Error saving to Google Drive:', error);
    return null;
  }
}

/**
 * Convert PDF to images for processing (if needed)
 */

/**
 * Main function to process receipt emails (ENHANCED)
 */
function processReceiptEmails() {
  try {
    console.log('Starting receipt processing...');
    
    // First, run auto-labeling if enabled
    if (CONFIG.AUTO_LABEL_ENABLED) {
      autoLabelReceiptEmails();
    }
    
    // Get unprocessed emails with the receipt label
    const label = GmailApp.getUserLabelByName(CONFIG.EMAIL_LABEL);
    if (!label) {
      throw new Error(`Gmail label "${CONFIG.EMAIL_LABEL}" not found. Please create it first.`);
    }
    
    const threads = label.getThreads();
    console.log(`Found ${threads.length} threads to process`);
    
    if (threads.length === 0) {
      console.log('No emails found with the "Receipts" label.');
      console.log('Auto-labeling is ' + (CONFIG.AUTO_LABEL_ENABLED ? 'enabled' : 'disabled'));
      return;
    }
    
    let processedCount = 0;
    
    for (const thread of threads) {
      const messages = thread.getMessages();
      console.log(`Thread "${thread.getFirstMessageSubject()}" has ${messages.length} messages`);
      
      for (const message of messages) {
        // Skip if already processed
        if (hasLabel(message, CONFIG.PROCESSED_LABEL)) {
          console.log(`Skipping already processed message: ${message.getSubject()}`);
          continue;
        }
        
        console.log(`Processing email: ${message.getSubject()}`);
        const hasAttachments = processEmailAttachments(message);
        
        if (hasAttachments) {
          processedCount++;
          // Mark as processed
          markAsProcessed(message);
        } else {
          console.log(`No valid attachments found in: ${message.getSubject()}`);
        }
      }
    }
    
    console.log(`Receipt processing completed. Processed ${processedCount} emails with attachments.`);
    
  } catch (error) {
    console.error('Error processing receipts:', error);
    throw error;
  }
}

/**
 * Process attachments in an email message (ENHANCED to handle PDFs)
 */
function processEmailAttachments(message) {
  const attachments = message.getAttachments();
  console.log(`Found ${attachments.length} attachments in email`);
  
  let hasValidAttachments = false;
  
  for (const attachment of attachments) {
    const contentType = attachment.getContentType();
    console.log(`Attachment: ${attachment.getName()}, Type: ${contentType}`);
    
    // Check if attachment is an image or PDF
    if (contentType.startsWith('image/') || contentType === 'application/pdf') {
      hasValidAttachments = true;
      console.log(`Processing file: ${attachment.getName()}`);
      
      try {
        let receiptData = null;
        
        if (contentType.startsWith('image/')) {
          // Process image
          receiptData = extractReceiptDataFromImage(attachment);
        } else if (contentType === 'application/pdf') {
          // Process PDF with Gemini AI
          receiptData = extractReceiptDataFromPDF(attachment);
        }

        // After each API call to respect rate limits
        console.log('Adding 1-second delay to respect API rate limits...');
        Utilities.sleep(1000);

        if (receiptData) {
          // Save to Google Drive with the extracted data for proper naming
          const timestamp = message.getDate();
          const driveInfo = saveReceiptToDrive(attachment, receiptData, timestamp);
          
          saveToSheet(receiptData, message, driveInfo);
          console.log('Receipt data saved successfully:', receiptData);
        } else {
          console.log('No receipt data extracted from file');
        }
      } catch (error) {
        console.error(`Error processing attachment ${attachment.getName()}:`, error);
        Utilities.sleep(1000);
      }
    } else {
      console.log(`Skipping unsupported attachment: ${attachment.getName()}`);
    }
  }
  
  return hasValidAttachments;
}

/**
 * Convert PDF to image using Google Drive API (alternative approach)
 */
function convertPDFToImage(pdfBlob) {
  try {
    console.log('Attempting to convert PDF to image...');
    
    // Create a temporary file in Drive
    const tempFolder = getOrCreateDriveFolder();
    const tempFile = tempFolder.createFile(pdfBlob.setName('temp_pdf_' + Date.now() + '.pdf'));
    
    // Try to get PDF as image using Drive API
    try {
      // This is a workaround - Google Apps Script doesn't have direct PDF to image conversion
      // We'll try to use Google Drive's preview capability
      const fileId = tempFile.getId();
      
      // Get the PDF as image via Google Drive export (this may not always work)
      const exportUrl = `https://drive.google.com/uc?export=view&id=${fileId}`;
      
      console.log('PDF conversion not directly supported in Google Apps Script');
      console.log('Consider using Google Cloud Document AI or converting PDF to images externally');
      
      // Clean up temp file
      tempFile.setTrashed(true);
      
      return null;
      
    } catch (conversionError) {
      // Clean up temp file
      tempFile.setTrashed(true);
      throw conversionError;
    }
    
  } catch (error) {
    console.error('Error converting PDF to image:', error);
    return null;
  }
}

/**
 * Extract receipt data from PDF (with fallback methods)
 */
function extractReceiptDataFromPDF(attachment) {
  try {
    console.log('Processing PDF file...');
    
    // Method 1: Try direct text extraction if PDF has text layer
    const pdfBlob = attachment.copyBlob();
    console.log(`PDF Size: ${pdfBlob.getBytes().length} bytes`);
    
    // Method 2: Since Gemini AI doesn't support PDF directly, we'll try alternative approaches
    console.log('Note: Direct PDF processing with Gemini AI is not supported');
    console.log('Attempting alternative PDF processing methods...');
    
    // Try to convert PDF to image (this is limited in Google Apps Script)
    const imageBlob = convertPDFToImage(pdfBlob);
    
    if (imageBlob) {
      console.log('Successfully converted PDF to image, processing with Gemini AI...');
      return extractReceiptDataFromImageBlob(imageBlob);
    }
    
    // Method 3: Fallback - create a manual entry prompt
    console.log('PDF to image conversion not available');
    console.log('Creating placeholder entry for manual processing...');
    
    return {
      payee: 'PDF_MANUAL_ENTRY_REQUIRED',
      total_amount: 0,
      purchase_date: '',
      description: 'PDF file - manual entry required. Gemini AI cannot process PDF files directly.',
      accuracy_percentage: 0
    };
    
  } catch (error) {
    console.error('Error extracting receipt data from PDF:', error);
    
    // Return placeholder data for PDF files that couldn't be processed
    return {
      payee: 'PDF_PROCESSING_ERROR',
      total_amount: 0,
      purchase_date: '',
      description: 'PDF processing failed: ' + error.message,
      accuracy_percentage: 0
    };
  }
}

/**
 * Extract receipt data from image blob (helper function)
 */
function extractReceiptDataFromImageBlob(imageBlob) {
  try {
    console.log('Processing image blob with Gemini AI...');
    
    const base64Image = Utilities.base64Encode(imageBlob.getBytes());
    const mimeType = imageBlob.getContentType();
    
    console.log(`Image type: ${mimeType}, Size: ${imageBlob.getBytes().length} bytes`);
    
    const prompt = `
    Please analyze this receipt/voucher image and extract the following information. Return ONLY a valid JSON object with no markdown formatting or code blocks:
    
    {
      "payee": "Name of the store/merchant/payee",
      "total_amount": "Total amount as decimal number (e.g., 430.00, 25.50)",
      "purchase_date": "Date of purchase (YYYY-MM-DD format if possible)",
      "description": "General description or particulars of the payment/transaction",
      "accuracy_percentage": "Your HONEST confidence in the overall extraction accuracy as a percentage (0-100)"
    }
    `;
    
    const requestBody = {
      contents: [{
        parts: [
          { text: prompt },
          {
            inline_data: {
              mime_type: mimeType,
              data: base64Image
            }
          }
        ]
      }]
    };
    
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=${CONFIG.GEMINI_API_KEY}`;
    
    const options = {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    };
    
    console.log('Calling Gemini AI API...');
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();
    
    if (responseCode !== 200) {
      throw new Error(`API request failed with code ${responseCode}: ${responseText}`);
    }
    
    const responseData = JSON.parse(responseText);
    
    if (responseData.candidates && responseData.candidates[0]) {
      const content = responseData.candidates[0].content.parts[0].text;
      const cleanedContent = cleanJsonResponse(content);
      
      try {
        const receiptData = JSON.parse(cleanedContent);
        console.log('Parsed receipt data from image blob:', receiptData);
        return receiptData;
      } catch (parseError) {
        console.error('Error parsing JSON response from image blob:', parseError);
        return null;
      }
    }
    
    return null;
    
  } catch (error) {
    console.error('Error processing image blob:', error);
    return null;
  }
}

/**
 * Clean and extract JSON from Gemini AI response
 */
function cleanJsonResponse(content) {
  try {
    // Remove markdown code blocks if present
    let cleanContent = content.trim();
    
    // Remove ```json and ``` if present
    if (cleanContent.startsWith('```json')) {
      cleanContent = cleanContent.replace(/^```json\s*/, '');
    }
    if (cleanContent.startsWith('```')) {
      cleanContent = cleanContent.replace(/^```\s*/, '');
    }
    if (cleanContent.endsWith('```')) {
      cleanContent = cleanContent.replace(/\s*```$/, '');
    }
    
    // Remove any remaining backticks at the beginning or end
    cleanContent = cleanContent.replace(/^`+|`+$/g, '');
    
    return cleanContent.trim();
  } catch (error) {
    console.error('Error cleaning JSON response:', error);
    return content;
  }
}

/**
 * Extract receipt data using Gemini AI from image
 */
function extractReceiptDataFromImage(attachment) {
  try {
    console.log('Starting receipt data extraction from image...');
    
    // Convert attachment to base64
    const imageBlob = attachment.copyBlob();
    const base64Image = Utilities.base64Encode(imageBlob.getBytes());
    const mimeType = imageBlob.getContentType();
    
    console.log(`Image type: ${mimeType}, Size: ${imageBlob.getBytes().length} bytes`);
    
    // Updated prompt with new structure
    const prompt = `
    Please analyze this receipt/voucher image and extract the following information. Return ONLY a valid JSON object with no markdown formatting or code blocks:
    
    {
      "payee": "Name of the store/merchant/payee",
      "total_amount": "Total amount as decimal number (e.g., 430.00, 25.50)",
      "purchase_date": "Date of purchase (YYYY-MM-DD format if possible)",
      "description": "General description or particulars of the payment/transaction (do not include individual item prices)",
      "accuracy_percentage": "Your HONEST confidence in the overall extraction accuracy as a percentage (0-100)"
    }
    `;
    
    const requestBody = {
      contents: [{
        parts: [
          { text: prompt },
          {
            inline_data: {
              mime_type: mimeType,
              data: base64Image
            }
          }
        ]
      }]
    };
    
    // Call Gemini AI API
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.0-flash:generateContent?key=${CONFIG.GEMINI_API_KEY}`;
    
    const options = {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
      },
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    };
    
    console.log('Calling Gemini AI API...');
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();
    
    console.log(`API Response Code: ${responseCode}`);
    
    if (responseCode !== 200) {
      console.error('API Error Response:', responseText);
      throw new Error(`API request failed with code ${responseCode}`);
    }
    
    const responseData = JSON.parse(responseText);
    console.log('Full API Response:', JSON.stringify(responseData, null, 2));
    
    if (responseData.candidates && responseData.candidates[0]) {
      const content = responseData.candidates[0].content.parts[0].text;
      console.log('Raw Gemini AI response:', content);
      
      // Clean the response before parsing
      const cleanedContent = cleanJsonResponse(content);
      console.log('Cleaned content for parsing:', cleanedContent);
      
      // Parse JSON response
      try {
        const receiptData = JSON.parse(cleanedContent);
        console.log('Parsed receipt data:', receiptData);
        
        // Log accuracy for monitoring
        console.log(`Accuracy assessment: ${receiptData.accuracy_percentage}%`);
        
        return receiptData;
      } catch (parseError) {
        console.error('Error parsing JSON response:', parseError);
        console.error('Raw content:', content);
        console.error('Cleaned content:', cleanedContent);
        
        // Try alternative parsing methods
        try {
          // Try to extract JSON using regex as fallback
          const jsonMatch = content.match(/\{[\s\S]*\}/);
          if (jsonMatch) {
            const extractedJson = jsonMatch[0];
            console.log('Attempting to parse extracted JSON:', extractedJson);
            const receiptData = JSON.parse(extractedJson);
            console.log('Successfully parsed extracted JSON:', receiptData);
            return receiptData;
          }
        } catch (regexParseError) {
          console.error('Regex extraction also failed:', regexParseError);
        }
        
        return null;
      }
    }
    
    console.error('No valid response from Gemini AI');
    return null;
    
  } catch (error) {
    console.error('Error extracting receipt data:', error);
    return null;
  }
}

/**
 * Save extracted data to Google Sheets (UPDATED with new column structure)
 */
function saveToSheet(receiptData, message, driveInfo) {
  try {
    const sheet = SpreadsheetApp.openById(CONFIG.SHEET_ID).getActiveSheet();
    
    // Updated headers to match your requirements
    const headers = sheet.getRange(1, 1, 1, 8).getValues()[0];
    if (!headers[0]) {
      sheet.getRange(1, 1, 1, 8).setValues([[
        'Date Processed', 'Purchase Date', 'Payee', 'Total Amount', 
        'Amount in Words', 'Description', 'File Link', 'Accuracy %'
      ]]);
    }
    
    // Prepare row data with new structure
    const now = new Date();
    const totalAmount = parseFloat(receiptData.total_amount) || 0;
    const amountInWords = numberToWords(totalAmount);
    
    const rowData = [
      now,
      receiptData.purchase_date || '',
      receiptData.payee || 'Unknown',
      totalAmount,
      amountInWords,
      receiptData.description || 'N/A',
      driveInfo ? driveInfo.viewUrl : 'N/A',
      receiptData.accuracy_percentage || 0
    ];
    
    // Add row to sheet
    sheet.appendRow(rowData);
    console.log('Data saved to sheet:', rowData);
    
    // Format the File Link as a clickable hyperlink
    if (driveInfo) {
      const lastRow = sheet.getLastRow();
      const linkCell = sheet.getRange(lastRow, 7); // Column G (File Link)
      linkCell.setFormula(`=HYPERLINK("${driveInfo.viewUrl}", "View Receipt")`);
    }
    
  } catch (error) {
    console.error('Error saving to sheet:', error);
    throw error;
  }
}

/**
 * Check if message has a specific label
 */
function hasLabel(message, labelName) {
  const thread = message.getThread();
  const labels = thread.getLabels();
  return labels.some(label => label.getName() === labelName);
}

/**
 * Mark message as processed
 */
function markAsProcessed(message) {
  try {
    let processedLabel = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
    if (!processedLabel) {
      processedLabel = GmailApp.createLabel(CONFIG.PROCESSED_LABEL);
    }
    
    const thread = message.getThread();
    thread.addLabel(processedLabel);
    
  } catch (error) {
    console.error('Error marking as processed:', error);
  }
}

/**
 * Setup function - run this once to create necessary labels and folders
 */
function setupLabels() {
  try {
    // Create main label
    let mainLabel = GmailApp.getUserLabelByName(CONFIG.EMAIL_LABEL);
    if (!mainLabel) {
      mainLabel = GmailApp.createLabel(CONFIG.EMAIL_LABEL);
      console.log(`Created label: ${CONFIG.EMAIL_LABEL}`);
    }
    
    // Create processed label
    let processedLabel = GmailApp.getUserLabelByName(CONFIG.PROCESSED_LABEL);
    if (!processedLabel) {
      processedLabel = GmailApp.createLabel(CONFIG.PROCESSED_LABEL);
      console.log(`Created label: ${CONFIG.PROCESSED_LABEL}`);
    }
    
    // Create Google Drive folder
    const driveFolder = getOrCreateDriveFolder();
    console.log(`Drive folder ready: ${driveFolder.getName()}`);
    
    console.log('Setup completed successfully');
    
    // Show current configuration
    console.log('=== Current Configuration ===');
    console.log(`Auto-labeling: ${CONFIG.AUTO_LABEL_ENABLED ? 'Enabled' : 'Disabled'}`);
    console.log(`Case sensitive: ${CONFIG.CASE_SENSITIVE ? 'Yes' : 'No'}`);
    console.log(`Keywords: ${CONFIG.SUBJECT_KEYWORDS.join(', ')}`);
    console.log(`Drive folder: ${CONFIG.DRIVE_FOLDER_NAME}`);
    
  } catch (error) {
    console.error('Error setting up labels:', error);
  }
}