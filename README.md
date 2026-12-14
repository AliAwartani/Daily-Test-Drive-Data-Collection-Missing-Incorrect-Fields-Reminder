# README – Customer Profile Validation & Data Quality Tool

## 1. Overview

The Customer Profile Validation & Data Quality Tool is an Excel VBA automation designed to review customer profiles, identify missing or incorrect information, and generate a data quality report.

The tool automatically checks customer records, highlights errors, categorises special profiles, and provides the option to prepare error notification emails in Microsoft Outlook.

It also generates a **Data Analysis Report** to measure data quality and track errors by salesperson.

---

## 2. Initial Setup

Before using the macro, ensure the following requirements are met.

### Required software
- Microsoft Excel (desktop version).
- Microsoft Outlook (if you want to generate email drafts).
- Excel macros must be enabled.

### Required lookup file

The macro requires an external lookup workbook:

**File name:** `LookUpData.xlsx`

**Expected location:**
`C:\MACROS\LookUpData.xlsx`

The lookup workbook must contain these worksheets:

1. `EMAIL_LIST` – used for email-related lookup information.
2. `NATIONALITIES&DEMOGHRAPHIC` – used for nationality and demographic validation.

**Important:** The lookup file must remain in the specified location. If it is moved, the file path in the VBA configuration must be updated.

---

## 3. How to Use the Tool

### Step 1 – Prepare your customer data

1. Open the Excel workbook containing the VBA macro.
2. Open the worksheet containing the customer export.
3. Paste the customer data into the worksheet.
4. Ensure the column structure is maintained.
5. Make sure the data includes its headers in row 1.

### Step 2 – Run the macro

1. Press `ALT + F8` on your keyboard.
2. Find the macro named:

   `ValidateAndCleanPhones`

3. Select it.
4. Click **Run**.
5. Wait for the validation process to finish.

The macro will automatically:
- Remove duplicate enquiries.
- Prepare the data table.
- Clear previous validation errors and formatting.
- Validate customer information.
- Highlight fields requiring attention.
- Categorise COMPANY and VIP profiles.
- Generate the final validation results.

**Do not interrupt Excel while the macro is running.**

---

## 4. What Does the Macro Check?

The macro performs several validation checks on each customer profile.

| Validation | Purpose |
|---|---|
| Phone Numbers | Checks phone number validity and identifies missing or incorrect numbers. |
| Customer Names | Checks customer name information. |
| Nationality | Validates nationality against the lookup data. |
| Demographic | Checks demographic information against the lookup data. |
| Customer ID | Checks customer identification information. |
| Date of Birth | Checks date of birth information. |
| Address | Checks customer address information. |
| Duplicate Enquiries | Removes duplicate enquiry records. |

The macro records identified issues in the **Errors** column (Column AE).

### Special profile categories

The macro identifies certain profiles separately:

- **COMPANY:** Profiles beginning with Messers. or Messrs.
- **VIP:** Profiles matching the recognised VIP titles and prefixes.

These records are categorised separately and excluded from the standard validation checks.

---

## 5. Outlook Error Notification Emails

After validation, Excel displays the following question:

**Would you like to save the error notification emails to your Outlook drafts?**

You have two options:

### YES – Save Drafts
- Creates error notification emails in Outlook.
- Groups the relevant error information into email notifications.
- Includes Magic Number, Enquiry Number, Errors and Username.
- Saves the emails as drafts.

### NO – Do Nothing
- Skips the email notification process.
- Continues automatically to the Data Analysis Report.

**Important:** Selecting YES saves emails as drafts. It does not automatically send them.

Review the drafts in Outlook before sending.

---

## 6. Data Analysis Report

After the validation and optional email process, the macro automatically creates or refreshes a worksheet named:

`Data Analysis Report`

This report provides an overview of the validation results and data quality performance.

It is designed to help monitor:
- Overall customer profile quality.
- Correct profiles.
- Profiles containing errors.
- Individual validation errors.
- Error distribution by salesperson.
- Salesperson-level data quality performance.

The report excludes COMPANY and VIP entries from its standard analysis.

---

## 7. Important Notes

1. Always use the correct customer export and preserve the expected column structure.
2. Do not rename the required lookup worksheets.
3. Ensure `LookUpData.xlsx` is accessible before running the macro.
4. Run the macro after importing the latest customer data.
5. Review highlighted fields and the Errors column to identify what needs correcting.
6. Review Outlook drafts before sending notification emails.
7. Check the Data Analysis Report after each validation run.
8. Previous validation errors and relevant highlighting are cleared when a new validation run begins.

---

## 8. Recommended Daily Workflow

1. Export the latest customer data.
2. Open the validation workbook.
3. Paste the customer data into the correct worksheet.
4. Run `ValidateAndCleanPhones`.
5. Wait for validation to complete.
6. Select YES or NO for Outlook notification drafts.
7. Review and correct the identified customer profile errors.
8. Review the Data Analysis Report.
9. Save your updated workbook.

---

**Purpose of the Tool**

The objective is to improve customer database accuracy, reduce incomplete customer profiles, identify data entry issues, and provide measurable visibility into customer data quality across the sales team.
