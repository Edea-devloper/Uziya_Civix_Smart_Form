# Employee questionnaire access

The web parts now allow every authenticated site employee to create a questionnaire and to see only questionnaires whose `SubmitterEmail` is their own address. The four property-pane groups remain elevated roles; they are not required for ordinary employees.

## Required SharePoint configuration

Apply these settings to both the Forms / Dashboard list and the Form Answers list:

1. Grant the organisation's employees group (for example, **Everyone except external users** or the approved Entra ID employees group) **Contribute** permission. Grant Read permission to the municipality and questionnaire configuration lists, and Add/Read as needed to the document library.
2. In **List settings → Advanced settings → Item-level Permissions**, select **Read items that were created by the user** and **Create items and edit items that were created by the user**.
3. Grant the configured Admin, Program Manager, Innovation Leader, and Data Person groups the appropriate elevated list permissions. These roles must retain access to records required by their role.

Item-level permissions are essential: client-side filtering improves the dashboard experience, but only SharePoint permissions prevent a person from using a direct list URL or REST call to read another employee's data.

## Normal employee acceptance test

Use a non-admin account that is in none of the four property-pane groups:

1. Open the questionnaire page and save a draft, then submit it.
2. Open the dashboard. The employee's draft/submission must appear; another employee's form must not.
3. Open the employee's form link and confirm their own draft can be continued.
4. Try another employee's form URL and confirm SharePoint returns access denied (or the web part does not load it).
