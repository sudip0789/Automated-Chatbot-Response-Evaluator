const OPENAI_API_KEY = PropertiesService.getScriptProperties().getProperty('OPENAI_API_KEY');
const SPREADSHEET_NAME_PREFIX = "Chat History ";

const QUESTION_COLUMN_NAME = "Question";
const ANSWER_COLUMN_NAME = "Answer";
const STATUS_COLUMN_NAME = "Issue Status";

// Thresholds for determining matches.
const SIMILARITY_THRESHOLD = 0.7;
const RESPONSE_SIMILARITY_THRESHOLD = 0.7;


// Run this function to process the logs.
function processChatbotLogsByMonthTabs() {
  const monthNames = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];

  // Determine Target Month and Year
  const today = new Date();
  const dates = {
    processing: new Date(today.getFullYear(), today.getMonth() - 1, 1),
    ref1: new Date(today.getFullYear(), today.getMonth() - 2, 1),
    ref2: new Date(today.getFullYear(), today.getMonth() - 3, 1),
    ref3: new Date(today.getFullYear(), today.getMonth() - 4, 1)
  };

  const processingInfo = {
    year: dates.processing.getFullYear(),
    monthName: monthNames[dates.processing.getMonth()]
  };
  Logger.log(`Processing data for: ${processingInfo.monthName} ${processingInfo.year}`);

  const referenceInfos = [
    { year: dates.ref1.getFullYear(), monthName: monthNames[dates.ref1.getMonth()] },
    { year: dates.ref2.getFullYear(), monthName: monthNames[dates.ref2.getMonth()] },
    { year: dates.ref3.getFullYear(), monthName: monthNames[dates.ref3.getMonth()] }
  ];
  Logger.log(`Using reference data from: ${referenceInfos.map(r => r.monthName).join(', ')}`);


  // Fetch Data from the Correct Tabs and Spreadsheets
  const { sheet: processingSheet, data: currentMonthData, headers } = getSheetData(processingInfo.year, processingInfo.monthName);
  if (!processingSheet) {
      Logger.log("Could not find the sheet for the month to be processed. Exiting.");
      SpreadsheetApp.getUi().alert(`Sheet for "${processingInfo.monthName} ${processingInfo.year}" not found!`);
      return;
  }
  addMissingColumns(processingSheet, headers, currentMonthData);
  
  let referenceData = [];
  referenceInfos.forEach(info => {
    const { data } = getSheetData(info.year, info.monthName);
    if (data) {
      referenceData = referenceData.concat(data);
    }
  });

  Logger.log(`Found ${currentMonthData.length} rows to process and ${referenceData.length} total reference rows.`);

  // --- 3. Process the Data (This logic remains largely the same) ---
  const colIdx = {
    question: headers.indexOf(QUESTION_COLUMN_NAME),
    answer: headers.indexOf(ANSWER_COLUMN_NAME),
    status: headers.indexOf(STATUS_COLUMN_NAME),
  };
  // Ensure all columns exist before proceeding
  for (const key in colIdx) {
    if (colIdx[key] === -1) {
      throw new Error(`Column "${key}" not found in sheet "${processingInfo.monthName}". Please check your configuration.`);
    }
  }
  
  const referenceQuestions = referenceData.map(row => preprocessText(row[colIdx.question]));
  const referenceEmbeddings = getOpenAIEmbeddings(referenceQuestions);

  const statusesToUpdate = [];
  for (let i = 0; i < currentMonthData.length; i++) {
    const row = currentMonthData[i];
    const originalRowIndex = i + 2; // +1 for 1-based index, +1 for header
    const currentQuestionText = preprocessText(row[colIdx.question]);
    
    const currentEmbedding = getOpenAIEmbeddings([currentQuestionText])[0];
    if (!currentEmbedding) continue; // Skip if embedding fails

    let bestMatch = { index: -1, score: -1 };
    referenceEmbeddings.forEach((refEmbedding, j) => {
      const score = cosineSimilarity(currentEmbedding, refEmbedding);
      if (score > bestMatch.score) {
        bestMatch = { index: j, score: score };
      }
    });

    let newStatus = "";
    if (bestMatch.score >= SIMILARITY_THRESHOLD) {
      const matchedRow = referenceData[bestMatch.index];
      const responseSim = checkResponseSimilarity(row[colIdx.answer], matchedRow[colIdx.answer]);
      newStatus = determineIssueStatus(matchedRow[colIdx.status], bestMatch.score, responseSim, true);
    } else {
      newStatus = "New Question";
    }
    
    statusesToUpdate.push({ rowIndex: originalRowIndex, status: newStatus });
  }

  // Write New Statuses back to the Sheet
  statusesToUpdate.forEach(update => {
    processingSheet.getRange(update.rowIndex, colIdx.status + 1).setValue(update.status);
  });
  
  Logger.log("Processing complete!");
  SpreadsheetApp.getUi().alert(`Processing for "${processingInfo.monthName}" is complete!`);
}

/**
 * Helper function to find and open the correct spreadsheet and get data from a specific tab.
 * @param {number} year The year of the spreadsheet (e.g., 2025).
 * @param {string} monthName The name of the tab (e.g., "September").
 * @return {{sheet: GoogleAppsScript.Spreadsheet.Sheet | null, data: any[][] | null, headers: string[] | null}}
 */
function getSheetData(year, monthName) {
  try {
    const spreadsheetName = SPREADSHEET_NAME_PREFIX + year;

    // Find the file in Google Drive by its name
    const files = DriveApp.getFilesByName(spreadsheetName);

    if (!files.hasNext()) {
      Logger.log(`Spreadsheet "${spreadsheetName}" not found in your Google Drive.`);
      return { sheet: null, data: null, headers: null };
    }

    // Get the file and open it using its unique ID
    const file = files.next();
    const spreadsheet = SpreadsheetApp.openById(file.getId());

    const sheet = spreadsheet.getSheetByName(monthName);
    if (!sheet) {
      Logger.log(`Sheet "${monthName}" not found in "${spreadsheetName}".`);
      return { sheet: null, data: null, headers: null };
    }
    const range = sheet.getDataRange();
    const values = range.getValues();
    const headers = values.shift(); // Remove header
    return { sheet, data: values, headers };

  } catch (e) {
    Logger.log(`Error accessing sheet ${monthName} for year ${year}: ${e.message}`);
    return { sheet: null, data: null, headers: null };
  }
}

/**
 * Calls the OpenAI API to get embeddings for a list of texts.
 * @param {string[]} texts An array of strings to get embeddings for.
 * @return {number[][]} An array of embedding vectors.
 */
function getOpenAIEmbeddings(texts) {
  if (!texts || texts.length === 0) return [];
  const url = "https://api.openai.com/v1/embeddings";
  const options = {
    method: "post",
    contentType: "application/json",
    headers: {
      Authorization: "Bearer " + OPENAI_API_KEY,
      "User-Agent": "AppsScript" 
    },
    payload: JSON.stringify({
      input: texts,
      model: "text-embedding-3-small",
    }),
    muteHttpExceptions: true,
  };

  const response = UrlFetchApp.fetch(url, options);
  const responseData = JSON.parse(response.getContentText());

  if (responseData.data) {
    return responseData.data.map(item => item.embedding);
  } else {
    Logger.log("OpenAI API Error: " + response.getContentText());
    return [];
  }
}

/**
 * Cleans and preprocesses text for better matching.
 * @param {string} text The input text.
 * @return {string} The cleaned text.
 */
function preprocessText(text) {
  if (text === null || typeof text === 'undefined' || text.toString().trim() === "") {
    return "no message sent";
  }
  let processedText = text.toString().toLowerCase().trim();
  processedText = processedText.replace(/[^\w\s\?\!\.\,\-]/g, ''); // Remove special characters
  processedText = processedText.replace(/\s+/g, ' '); // Remove multiple spaces
  return processedText || "no message sent";
}

/**
 * Determines the issue status based on matching criteria.
 * @param {string} matchedStatus The status of the matched question.
 * @param {number} questionSimilarity The similarity score of the questions.
 * @param {number} responseSimilarity The similarity score of the answers.
 * @param {boolean} hasMatch Whether a suitable match was found.
 * @return {string} The calculated issue status ('New Question', 'None', or 'Open').
 */
function determineIssueStatus(matchedStatus, questionSimilarity, responseSimilarity, hasMatch) {
  if (!hasMatch || questionSimilarity < SIMILARITY_THRESHOLD) {
    return "New Question";
  }

  const normalizedStatus = (matchedStatus || "").toLowerCase().trim();

  // Check if previous issue was resolved (includes blanks/empty values)
  if (['none', 'closed', 'resolved', ''].includes(normalizedStatus)) {
    if (responseSimilarity >= RESPONSE_SIMILARITY_THRESHOLD) {
      return "None"; // Same question, same answer, previously resolved
    } else {
      return "Open"; // Same question, different answer
    }
  } else {
    return "Open"; // Previous issue was not resolved
  }
}

/**
 * Checks if two responses are similar by getting their embeddings and calculating cosine similarity.
 * @param {string} response1 The first response.
 * @param {string} response2 The second response.
 * @return {number} The similarity score between 0 and 1.
 */
function checkResponseSimilarity(response1, response2) {
  const texts = [preprocessText(response1), preprocessText(response2)];
  const embeddings = getOpenAIEmbeddings(texts);

  if (embeddings.length === 2) {
    return cosineSimilarity(embeddings[0], embeddings[1]);
  }
  return 0.0;
}

/**
 * Checks for and adds required columns if they are missing from the sheet.
 */
function addMissingColumns(sheet, headers, data) {
  const requiredColumns = [
    "Issue Type", 
    "Issue Status", 
    "Issue Priority", 
    "Team comment", 
    "Translation-question", 
    "Translation-response"
  ];

  const newHeadersToAdd = [];
  requiredColumns.forEach(colName => {
    // Check if the header already exists
    if (!headers.includes(colName)) {
      newHeadersToAdd.push(colName);
    }
  });

  // If we found any missing columns, add them
  if (newHeadersToAdd.length > 0) {
    Logger.log(`Adding missing columns: ${newHeadersToAdd.join(', ')}`);
    
    newHeadersToAdd.forEach(h => headers.push(h));
    
    // Add a corresponding empty cell to every data row in our script
    data.forEach(row => {
      newHeadersToAdd.forEach(() => row.push('')); 
    });
    
    // Write the newly created headers back to the actual Google Sheet
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
}

/**couldn't find a cosine similarity built-in function similar to scikit-learn's 
cosine_similarity function. Feel free to update the below 3 functions if anything
similar gets available for apps script**/

/**
 * Calculates the cosine similarity between two vectors.
 * @param {number[]} vecA The first vector.
 * @param {number[]} vecB The second vector.
 * @return {number} The cosine similarity score.
 */
function cosineSimilarity(vecA, vecB) {
  const dot = dotProduct(vecA, vecB);
  const normA = calculateNorm(vecA);
  const normB = calculateNorm(vecB);
  if (normA === 0 || normB === 0) return 0;
  return dot / (normA * normB);
}

/**
 * Calculates the dot product of two vectors.
 * @param {number[]} vecA The first vector.
 * @param {number[]} vecB The second vector.
 * @return {number} The dot product.
 */
function dotProduct(vecA, vecB) {
  let product = 0;
  for (let i = 0; i < vecA.length; i++) {
    product += vecA[i] * vecB[i];
  }
  return product;
}

/**
 * Calculates the magnitude (Euclidean norm) of a vector.
 * @param {number[]} vec The vector.
 * @return {number} The norm of the vector.
 */
function calculateNorm(vec) {
  let sum = 0;
  for (let i = 0; i < vec.length; i++) {
    sum += vec[i] * vec[i];
  }
  return Math.sqrt(sum);
}
