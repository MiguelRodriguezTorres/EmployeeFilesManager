## 🌟 Project Title (H1)
# Google Sheets Employee Files Manager

## 📝 Short Description / Tagline (Optional, but Recommended)
A custom Google Apps Script solution designed for HR data management. This script automates the process of reading, parsing, and searching employee data in Google Sheets. Its core functionality is to dynamically determine the employment status (**Active/Inactive**) by analyzing the date of the last file entry.

## ✨ Features (What does it do?)
*   **Automated Data Parsing & Cleaning:** Automatically scans and cleans employee names and associated data within Google Sheets, ensuring data accuracy and consistency.
*   **Dynamic Status Management:** Automatically updates the 'Active' or 'Inactive' status for all employees based on a comparison with the current calendar year, providing real-time status tracking.
*   **Advanced Search Functionality:** Allows users to easily search and retrieve employee records by **Name** or **File Date**, significantly reducing manual data lookup time.

## 🚀 Getting Started (How to set it up?)
This guide walks you through setting up the **Google Sheets Employee Files Manager** in your Google Workspace account.

### Prerequisites
*   A valid Google Account (Gmail).
*   A pre-existing Google Sheet containing employee data.

### Step 1: Prepare Your Google Sheet (The Database)
1.  **Create/Select Sheet:** Open the Google Sheet where you want to manage your employee files.
2.  **Set Up Headers:** Ensure your sheet has clear header rows for all the data you need to process (e.g., Employee ID, Name, Last File Date, Status).

### Step 2: Open the Apps Script Editor
1.  In your Google Sheet, navigate to the menu bar and click **Extensions** $\rightarrow$ **Apps Script**.
    *   This opens the script editor in a new tab.

### Step 3: Create/Paste the Code (The Logic)
1.  **File Management:** In the Apps Script editor, you will see a default file named `Code.gs`. The project will also require separate files for the Models and Controllers. Create new `.gs` files as needed for the Controllers and Models (e.g., `SearchController.gs`).
2.  **Paste Code:** Copy the full script code provided in this repository and paste it into the appropriate files within the editor, replacing any default content.

### Step 4: Initial Execution and Authorization (The Deployment)
1.  **Save Project:** Click the **Save icon** (floppy disk) to save your script.
2.  **Run Initialization:** In the function dropdown menu at the top of the editor, select the `mainSetup()` function (e.g., `setupManager`) and click the **Run button** ($\triangleright$).
3.  **Authorization Flow:** Google will prompt you for permissions because the script needs permission to interact with your Sheet data. Follow the prompts:
    *   Select your Google Account.
    *   Review the requested permissions (it should be safe, as you are the owner).
    *   Click **Allow**.
4.  **Call Functions:** Use `=functionName()` to call the custom functions from the `Code.gs` file.

**Your manager is now deployed!** The script is set up within your spreadsheet and is ready to run manually or via automated triggers.