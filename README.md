# Automated Chatbot Response Analyzer

A solution built with Google Apps Script that runs automatically every month and analyzes chatbot conversation logs using OpenAI and Google APIs. This script leverages OpenAI's text embedding model to semantically compare user queries, categorizing new questions and flagging changed responses to provide actionable insights with minimal effort.

This project was initially developed to analyze logs for [KingbotGPT](https://libapps.sjsu.edu/kingbot/), a chatbot designed to answer questions of students and faculty regarding San Jose State University and Martin Luther King Library.

## The Problem
Manually sifting through thousands of user queries each month is time-consuming, inefficient, and prone to human error. Teams can miss emerging user trends, new questions, and critical regressions where a chatbot's performance has degraded, leading to a poor user experience.

## The Solution
This script provides a "set-it-and-forget-it" solution that runs automatically within a Google Sheet using a set trigger. Every month, it processes the previous month's chat logs, compares them against a historical baseline, and categorizes each conversation, allowing teams to focus their attention on what matters most.

## Key Features & Benefits
💡 Data-Driven Insights: Automatically identify new user needs and flag conversations where the chatbot's answers have changed, signaling a potential issue.

🤖 AI-Powered Semantic Analysis: Moves beyond simple keyword matching to understand the intent and meaning behind user questions, leading to far more accurate categorization.

⏱️ Drastically Reduce Manual Work: Automates a process that would otherwise take dozens of hours per month, freeing up team members for more strategic tasks.

📈 Track Performance Over Time: Provides a consistent, automated method for monitoring chatbot effectiveness and user engagement month over month.

🔗 Seamless G-Suite Integration: Lives and runs entirely within your existing Google Sheets workflow, requiring no external servers or complex setup.

## Technology Choices: The "Why"
This project made two key technical decisions to maximize efficiency and accessibility:

**Why Google Apps Script (vs. Python/Colab)?**
While a Python script could perform the analysis, Google Apps Script was chosen for its unique advantages in a collaborative business environment. It is serverless, natively integrated with Google Drive and Sheets, and features simple, reliable triggers for automation. This creates a robust, low-maintenance tool that is easily accessible to team members.

**Why Semantic Search (vs. Keyword Matching)?**
Traditional keyword searching is brittle. It would fail to match queries like "what is the price?" with "how much does it cost?". By using OpenAI's text embeddings, this script understands the semantic relationship between phrases, ensuring that questions with the same intent are correctly identified as duplicates, leading to a much more accurate analysis.

**Why an Efficient, Two-Step Embedding Process?**
To minimize API costs and execution time, the script is designed for efficiency. It first gets embeddings for all historical questions in a single, fast batch. It only proceeds to get embeddings for the corresponding answers after a high-confidence match between questions has already been found. This on-demand approach prevents unnecessary API calls.

## Tech Stack

**Google Apps Script:** Provides the coding environment and logic for the entire automation, including the monthly triggers. It includes powerful, built-in services to control Google products such as SpreadsheetApp and DriveApp.

**Google Sheets & Sheets API:** Acts as the database for storing all chat logs and as the user interface for viewing the script's output.

**Google Drive & Drive API:** Used to programmatically find the correct spreadsheet file each month by its name.

**OpenAI API:** Converts questions and answers into numerical vectors (embeddings), which allows the script to measure semantic similarity instead of just keyword matching using the text-embedding-3-small model.

**Google Cloud Platform:** The backend infrastructure used to manage the project's API permissions.

## Getting Started

This tool can be adapted for nearly any chatbot that logs conversations to a Google Sheet.

Setup: Create a Google Sheet with a separate tab for each month's logs (e.g., "January", "February").

Code: Create a new Google Apps Script project attached to the sheet and paste in the code.

## Configuration:

Update the SPREADSHEET_NAME_PREFIX and column name constants to match your setup.

Store your OpenAI API key securely in the script's Project Settings > Script Properties.

Link your Google Cloud Project by copying the project number in settings and enable the Google Sheets API and Google Drive API to grant the script necessary permissions.

Trigger: Set up a monthly time-driven trigger to run the main function automatically.

