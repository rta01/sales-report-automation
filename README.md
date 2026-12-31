# Columbus Group party-wise sales

A website that turns the monthly Tally registers of the 16 Columbus Group companies into the party-wise sales report in Excel.

Add a `.zip`, a `.rar`, a folder, or the single Excel files. The website reads them, checks them and gives you the finished report to download.

Files are read inside the browser. Nothing is uploaded, there is no database, and closing the page clears everything.

## Put it on GitHub

1. Sign in at github.com and create a new repository. Name it `columbus-sales-report` and choose **Private**.
2. On the empty repository page, click **uploading an existing file**.
3. Open this folder on your computer, select everything inside it (not the folder itself) and drag it onto the page.
4. Click **Commit changes**.

Do not upload any sales files. The website does not need them.

## Put it on Vercel

1. Sign in at vercel.com with your GitHub account.
2. Click **Add New**, then **Project**, and import `columbus-sales-report`.
3. Change nothing. Vercel reads the settings from `vercel.json`.
4. Click **Deploy**. You get the website address when it finishes.

After that, every change saved on GitHub goes live by itself.

Anyone who has the address can open the page, but they see an empty page: no company figures are stored in it.

## Every month

1. Drop the month's zip or rar on the page.
2. Also drop your party list or the last report. Every party on it is then listed with its sales person, and a last report also brings its earlier months.
3. Read the **Checks** list. Red points need action before you use the report.
4. Click **Download Excel report**.

## How the report is worked out

| Column | Rule |
| --- | --- |
| Company columns | Sum of **Taxable** per buyer: sales, less credit notes, plus B2C. Notes and journals without any GST are left out, unless you tick the option |
| Group | `Columbus Group` when the GSTIN is on the group list, otherwise `Others Group` |
| State | From the first two digits of the GSTIN. Without a GSTIN: the place of supply in the B2C file |
| Region | From the party list, otherwise from the state |
| Sale Team Person | From the party list or last report. Blank without one, and for new parties |
| Party Name | From the party list or last report, otherwise the spelling used most often in the registers |

**Nothing is counted twice.** Some sale registers already contain the credit notes and B2C bills. An entry with the same company, date, voucher number, buyer and amount counts once, however many files hold it.

**The company** comes from the heading inside the file, then from the folder name. If neither is clear, choose it in the file list.

**A party list** is an Excel sheet with the headings GSTIN, Party Name, Sale Team Person, State, Group and Region. New parties go to the end of the report; add them to your list with a sales person.

**An earlier report** is replaced only for the company and month whose sale register you add. Amounts typed as text are turned into real numbers.

## Change the lists

- Group GSTINs and the 16 companies: `src/engine/companies.ts`
- States and regions: `src/engine/gst.ts`

## For a developer

Needs Node 22.

```
npm install
npm run dev      # run on your computer
npm test         # run the tests
npm run build    # what Vercel runs
```

`src/engine` does the reading and calculating and does not depend on the page. `src/ui` is the page.
