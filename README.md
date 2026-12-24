# Document Automation System

A role-based web application, built on Google Sheets and Apps Script, that turns a completed form into a professional PDF and delivers it by email, with approval, tracking and online verification.

> **Portfolio demonstration.** All companies, people and figures shown are fictional.

![Dashboard](dashboard.png)

## Business Challenge

Quotations, receipts, certificates and letters are often prepared by hand from old files. Details are copied incorrectly, numbering is inconsistent, approvals are lost in messages, and there is no reliable record of what was sent, to whom and when.

## Solution

Each document type is a template with its own form, wording, colour and numbering. Once a form is submitted, the system completes the remaining steps.

**Form → Validation → Approval (if required) → PDF → Google Drive → Email → Register**

Five templates are included: **Quotation, Payment Receipt, Certificate, Offer Letter and Service Request**. New ones can be added in the application without changing any code.

## Key Features

**Document creation**
- Forms generated from the template, with a preview before the document is issued
- Line items with automatic subtotal, tax, total and amount in words
- Bulk creation of up to 200 documents from rows copied out of Excel or Google Sheets, with every row checked first
- Public form link for customers, with optional review before release

**Template editor**
- Custom fields: text, amount, date, percentage, choice list, line items and more
- Placeholders for document and email text, with a live preview
- Separate numbering, colour, layout and release rule for each template

**Control and delivery**
- Approval workflow, including approval of several documents at once
- Delivery queue with automatic retries and protection of the daily email quota
- Resend, void and copy functions, with a complete history for each document
- Verification code on every document, so that recipients can confirm it is genuine

**Management insight**
- Dashboard with delivery success, activity, template usage and automatically generated insights
- Searchable register with CSV export, activity log and weekly backup

The interface is responsive, works on desktop and mobile, and offers light and dark modes.

## Screenshots

**New document with preview**
![New document](new-document.png)

**Document record with history**
![Document record](document-record.png)

**Template editor**
![Template editor](template-editor.png)

**Bulk creation**
![Bulk creation](bulk-create.png)

**Approvals**
![Approvals](approvals.png)

**Public form on a mobile phone**

<img src="public-form.png" width="320" alt="Public service request form on a mobile phone">

## Security

- Authentication and authorisation are enforced on the server for every request
- Passwords are stored as salted PBKDF2 hashes, separately from the spreadsheet
- Accounts are locked for 15 minutes after five unsuccessful sign-in attempts
- Staff see only their own documents by default and cannot approve their own work, with the exception of administrators
- The public form has hourly and per-address limits to prevent misuse
- User input is protected against formula and HTML injection
- PDF files are stored in a private Google Drive folder

Staff should be given access to the web application only. The underlying spreadsheet should remain private to its owner.

## Technology

Google Sheets · Google Apps Script · Google Drive · Gmail · JavaScript · HTML · CSS

The system runs within a Google account and does not require a separate server.

## Installation

1. Create a new Google Sheet and open **Extensions → Apps Script**.
2. Replace the contents of `Code.gs` with the `Code.gs` file from this repository.
3. Add an HTML file named `Index`, paste in the contents of `Index.html`, and save.
4. Reload the spreadsheet and run **Automation → 1. Setup**. Grant the requested permissions, then run Setup again.
5. Optionally, run **Automation → Load demo data** to add 50 sample documents. No emails are sent to sample addresses.
6. In Apps Script, select **Deploy → New deployment → Web app**. Set *Execute as* to **Me** and *Who has access* to **Anyone**.
7. Open the web app and sign in with `admin` / `1234`. **Change this password immediately**, then enter the company details under Settings and clear the demo data before live use.

## Scope and Limitations

- Google limits the number of emails an account can send each day. Remaining documents stay in the queue until the quota is renewed.
- Verification confirms that a document was issued by the system. It is not a legally binding electronic signature.
- Company logos are not included in the standard layout, but could be developed as an extension.
- The system is designed for small teams and several thousand documents.
