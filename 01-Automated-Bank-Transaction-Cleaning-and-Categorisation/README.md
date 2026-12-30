# Automated Bank Transaction Cleaning and Categorisation Using Excel Power Query

**Project Category:** Real-World Problems Solved with Simulated Data\
**Project Type:** Data Cleaning and Process Automation\
**Tools:** Microsoft Excel, Power Query\
**Dataset:** 1,500 simulated bank and credit card transactions\
**Project Context:** Simulated freelance assignment inspired by an
Upwork client brief

------------------------------------------------------------------------

## 1. Executive Summary

This project involved developing an automated and maintainable Excel
solution for cleaning, standardising, categorising and validating messy
bank and credit card transaction data.

The project was inspired by an Upwork job brief from a client who
required an Excel expert to clean approximately 300 raw bank and credit
card transactions exported in TXT format and build an automated,
scalable categorisation system.

To simulate the business requirement and provide a more substantial
learning challenge, a dataset containing 1,500 synthetic transaction
records was created. The dataset included inconsistent date formats,
transaction descriptions, missing values, varying amount formats,
duplicate records and unrecognised transaction descriptions.

Using Excel Power Query, I developed a repeatable workflow that imports
and transforms the raw TXT data, applies merchant-based categorisation
rules, identifies data-quality issues and removes exact duplicate
records.

The solution also allows new transaction records and categorisation
rules to be incorporated through the existing workflow without manually
recategorising the entire dataset or rewriting the categorisation logic.

The outcome was a reusable transaction-processing workflow designed to
improve consistency, reduce repetitive manual work and make transaction
records easier to review.

## 2. Business Problem

Financial transaction exports can contain inconsistent and incomplete
information, making them difficult to analyse and manage.

Manually cleaning and categorising hundreds or thousands of transactions
can be time-consuming and may introduce human errors, particularly when
transaction descriptions vary or new merchants appear.

The simulated client required a solution that could:

-   Clean and standardise raw transaction records.
-   Categorise transactions automatically based on merchant
    descriptions.
-   Handle new transaction records without repeating the entire manual
    cleaning process.
-   Allow new merchant categorisation rules to be added easily.
-   Identify missing or invalid transaction information.
-   Detect and remove exact duplicate transaction records without
    incorrectly deleting legitimate transactions.
-   Produce a clean and maintainable Excel output.

**Project objective:** Develop an automated Excel-based
transaction-cleaning and categorisation system that can be refreshed as
new transaction data becomes available.

## 3. Skills and Tools Applied

### Technical skills

-   Microsoft Excel
-   Power Query data transformation
-   Importing and connecting to external TXT files
-   Data cleaning and standardisation
-   Text cleaning and transformation
-   Data type conversion
-   Conditional logic
-   Rule-based transaction categorisation
-   Query referencing and merging
-   Grouping and aggregation
-   Duplicate identification and handling
-   Data-quality validation
-   Automated data refresh

### Analytical and problem-solving skills

-   Understanding business requirements
-   Identifying data-quality risks
-   Establishing data validation rules
-   Designing reusable and maintainable processes
-   Distinguishing exact duplicates from transactions that share an ID
-   Handling missing, invalid and ambiguous information without
    inventing data
-   Testing automated workflows using new records and exception cases

## 4. Methodology

The project followed a structured data preparation and validation
process.

### 4.1 Data import and inspection

The raw transaction dataset was generated in TXT format and connected to
Excel through Power Query.

The dataset contained 1,500 simulated records with the following
original fields:

-   TransactionDate
-   Description
-   Amount
-   DrCr
-   TransactionID
-   Account
-   Currency

An additional Category field was generated through the categorisation
process, alongside a Data Quality Status field.

The raw dataset was inspected to identify inconsistencies and potential
data-quality issues before transformation.

### 4.2 Data cleaning and standardisation

Power Query was used to clean and standardise the transaction data.

The cleaning process addressed inconsistencies in transaction
descriptions, date formats, data types and other fields.

The workflow was designed to standardise information where the intended
meaning was clear while preserving incomplete or uncertain information
for review.

Missing values were not replaced with invented information.

![Figure 1: Power Query Editor showing the transaction data
transformation workflow and applied cleaning
steps.](screenshots/01-power-query-cleaning-workflow.png)

### 4.3 Automated transaction categorisation

A separate category rules table (`tblCategoryRules`) was created to hold
merchant keywords and their corresponding transaction categories.

Examples of the categorisation rules included:

  Merchant keyword   Category
  ------------------ ---------------
  Shoprite           Groceries
  Walmart            Groceries
  Uber Eats          Dining Out
  Uber               Transport
  Bolt               Transport
  Shell              Fuel
  TotalEnergies      Fuel
  Netflix            Entertainment
  Amazon             Shopping
  MTN                Utilities
  KFC                Dining Out
  Air Peace          Travel
  MedPlus Pharmacy   Healthcare
  School Fees        Education
  Rent Payment       Housing
  Salary Payment     Income
  POS Reversal       Refunds

The categorisation process was designed to identify merchant keywords
within transaction descriptions rather than depend on exact matches.

Specific keywords were prioritised where necessary. For example,
`UBER EATS` was categorised as Dining Out, while a standard `UBER`
transaction was categorised as Transport.

Transactions without a matching rule were assigned to `Uncategorized`
rather than being forced into an assumed category.

Blank merchant keywords and categories in the rules table were retained
as null values and were not treated as valid categorisation rules.

A key feature of this approach is that new merchant rules can be added
to the rules table and applied after refreshing the queries, without
rewriting the main categorisation logic.

![Figure 2: Merchant categorisation rules table mapping transaction
description keywords to predefined spending and income
categories.](screenshots/02-category-rules.png)

### 4.4 Data-quality validation

A custom Data Quality Status column was created to identify incomplete
or invalid transaction records.

The validation checks covered:

-   Missing or invalid transaction dates.
-   Missing descriptions.
-   Missing or invalid amounts.
-   Missing or invalid debit/credit indicators.
-   Missing transaction IDs.
-   Missing or invalid account values.
-   Missing categories.
-   Missing currency values.

The accepted account values were Savings, Current, Mastercard and Visa.
Debit/credit indicators were expected to be DR or CR.

Records that did not meet the defined requirements were flagged for
review.

The approach deliberately avoided inventing missing dates, amounts,
account values or other transaction details.

![Figure 3: Automated data-quality validation showing records that
passed validation and records flagged for missing or invalid
information.](screenshots/03-data-quality-validation.png)

### 4.5 Duplicate identification and handling

Duplicate handling was incorporated into the main Power Query cleaning
workflow.

The `Removed Duplicates` step used Power Query's `Table.Distinct`
transformation to remove duplicate rows based on the transaction fields
present at that stage of the query.

The process was designed to distinguish exact duplicate records from
different transactions that happened to share the same TransactionID.

A repeated transaction ID alone was not treated as sufficient evidence
that two transactions were identical.

During testing, two different transaction records sharing the same ID
were retained, while an identical duplicate transaction was removed.

This approach helped prevent the accidental deletion of legitimate
transaction records.

![Figure 4: Power Query exact duplicate removal using the Table.Distinct
transformation on the transaction
dataset.](screenshots/04-duplicate-removal.png)

### 4.6 Final output and refresh process

The cleaned and categorised transaction data was made available through
the `Transactions_Final` query.

The workflow remained connected to the original external TXT file.

When new transaction records or categorisation rules were added, the
source or rules table could be updated and the workbook refreshed using
**Data → Refresh All**.

This allowed the existing transformation and categorisation workflow to
process new records.

## 5. Results and Testing

The solution was tested using new transaction records, unfamiliar
merchant descriptions, incomplete records and duplicate transaction
scenarios.

### 5.1 New transaction and categorisation tests

Five new transaction records were appended to the external TXT source to
test whether the existing workflow could process additional data.

  ----------------------------------------------------------------------------
  Transaction ID Test           Expected        Actual category Result
                 description    category                        
  -------------- -------------- --------------- --------------- --------------
  TXNTEST011     POS/SHOPRITE   Groceries       Groceries       Passed
                 PORT HARCOURT                                  

  TXNTEST012     SALARY PAYMENT Income          Income          Passed

  TXNTEST013     SHELL SERVICE  Fuel            Fuel            Passed
                 STATION                                        

  TXNTEST014     WAL MART       Groceries       Groceries       Passed
                 ONLINE                                         

  TXNTEST015     UNKNOWN        Uncategorized   Uncategorized   Passed
                 MERCHANT ABUJA                                 
  ----------------------------------------------------------------------------

All five records appeared in the final output after refreshing the
workbook.

The records also returned `OK` in the Data Quality Status column.

The Walmart transaction was deliberately entered as a credit transaction
to verify that categorisation was based on the transaction description
rather than assuming that every credit represented income.

![Figure 5: Final transaction output showing five newly added records,
their automated categories and successful data-quality validation after
refreshing the workbook.](screenshots/05-final-test-results.png)

### 5.2 New categorisation rule test

A new merchant rule was added to the category rules table:

-   Merchant keyword: UBER TRIP
-   Category: Transport

A new transaction containing `UBER TRIP REF998721` was subsequently
added to the source data.

After refreshing the workbook, the transaction was automatically
categorised as Transport without modifying the main categorisation
logic.

**Result:** The dynamic categorisation rules successfully incorporated
the new merchant rule.

### 5.3 Unknown merchant test

A transaction containing an unrecognised merchant description,
Greenmart, was introduced without adding a corresponding category rule.

After refreshing the workbook, the transaction was assigned to
`Uncategorized`.

**Result:** Unrecognised merchants were not automatically assigned an
unsupported category.

### 5.4 Data-quality validation tests

Different incomplete or invalid transaction records were introduced to
test the Data Quality Status column.

  Test case                        Expected validation result   Observed outcome
  -------------------------------- ---------------------------- ------------------
  Missing amount                   Missing/Invalid Amount       Flagged
  Missing currency                 Missing Currency             Flagged
  Missing transaction ID           Missing Transaction ID       Flagged
  Invalid DrCr value (`UNKNOWN`)   Missing/Invalid DrCr         Flagged
  Missing account value            Missing/Invalid Account      Flagged
  Missing description              Missing Description          Flagged
  Complete and valid transaction   OK                           Returned OK

A combined test containing both an invalid DrCr value and a missing
transaction ID successfully returned both issues in the same Data
Quality Status field.

Missing dates are also covered by the validation logic. The intended
treatment is to leave the original date blank and flag the record rather
than invent a replacement.

### 5.5 Duplicate transaction test

Duplicate handling was tested using records with the same TransactionID.

**Scenario A: Same transaction ID, different transaction details**

A Shell transaction and a Walmart transaction shared the same
transaction ID but had different descriptions and transaction details.

Both records were retained.

**Scenario B: Exact duplicate transaction**

An identical copy of the Shell transaction was added to the source data.

After refreshing the workbook, only one copy of the exact duplicate
Shell transaction remained. The Walmart transaction with different
details was retained.

**Result:** Exact duplicate records were removed without automatically
deleting transactions simply because they shared an ID.

### 5.6 Overall test outcome

The tests demonstrated that the workflow could:

-   Process newly added transaction records.
-   Apply existing merchant categorisation rules.
-   Incorporate new categorisation rules.
-   Identify unrecognised merchants.
-   Flag missing and invalid transaction information.
-   Remove exact duplicate records while retaining different
    transactions.
-   Update the final output through a refresh process.

## 6. Recommendations

Based on the solution developed, the following recommendations would
support its use in a real transaction-processing environment.

### 6.1 Review flagged records before correction

Records with missing, invalid or ambiguous information should be
reviewed against the original bank statement or verified transaction
source.

Corrections should only be made when reliable supporting information is
available.

### 6.2 Maintain and update the category rules table

The category rules table should be maintained as new merchants and
transaction descriptions appear.

Specific merchant keywords should be prioritised over generic keywords
to reduce incorrect categorisation.

### 6.3 Review transactions with conflicting identifiers

Records with repeated transaction IDs but different transaction details
should be investigated rather than automatically deleted.

This is important because transaction IDs may be repeated or incorrectly
assigned in the source data.

### 6.4 Preserve the original transaction source

The original TXT export should be retained as the source record.

Cleaning and standardisation should happen within the transformation
workflow so that the original transaction information remains available
for verification.

### 6.5 Perform periodic data-quality reviews

The Data Quality Status column should be monitored regularly to identify
recurring problems such as missing transaction IDs, invalid account
values and incomplete transaction records.

### 6.6 Validate the solution against real transaction data before deployment

Although the workflow was tested using simulated transaction records, it
should be validated against the intended client's actual export format
and business rules before being used in a live financial environment.

## 7. Conclusion

This project demonstrated how Excel Power Query can be used to develop a
repeatable and maintainable workflow for cleaning, categorising and
validating bank and credit card transaction data.

Rather than relying on manual categorisation and repeated spreadsheet
corrections, the solution uses a separate merchant rules table,
automated transformation steps, data-quality checks and duplicate
handling logic.

The testing process demonstrated that the workflow could process new
records, incorporate new merchant rules, identify incomplete information
and distinguish exact duplicates from transactions that merely shared an
ID.

The project strengthened my practical experience in Excel data
preparation, Power Query automation, data-quality validation and
designing solutions around business requirements.

**Project transparency:** This was an independent learning and portfolio
project developed using synthetic transaction data. It was inspired by a
real Upwork job brief and was not commissioned by or delivered to an
actual client.
