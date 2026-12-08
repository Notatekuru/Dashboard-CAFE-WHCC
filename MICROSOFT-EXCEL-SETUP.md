# Microsoft Excel Online setup — Dashboard CAFE WHCC

The dashboard is deployed at https://dashboard-cafe-whcc.vercel.app and uses Microsoft Graph delegated permissions to access a workbook in the signed-in user's OneDrive.

## 1. Upload the workbook

1. Open https://onedrive.live.com/ (personal Microsoft account) or your organization's OneDrive.
2. Upload the .xlsx workbook.
3. Ensure the workbook contains a worksheet named **Data Keuangan**.
4. The first row must contain at least **ID Tanggal** and **Total Uang**. Recommended columns:
   - ID Tanggal
   - Tanggal
   - Bulan
   - Tahun
   - Total Uang
   - Selisih
   - Persentase

## 2. Register the web application

1. Open https://entra.microsoft.com/#view/Microsoft_AAD_RegisteredApps/ApplicationsListBlade.
2. Select **New registration**.
3. Name: `Dashboard CAFE WHCC`.
4. Supported account types: **Accounts in any organizational directory and personal Microsoft accounts**.
5. Under Redirect URI choose **Single-page application (SPA)** and enter exactly:
   `https://dashboard-cafe-whcc.vercel.app`
6. Register the application and copy its **Application (client) ID**.

Do not create or share a client secret. This website uses the public-client authorization-code flow with PKCE; a client ID is not a password.

## 3. Add Microsoft Graph permissions

1. Open **API permissions** for the app registration.
2. Select **Add a permission** → **Microsoft Graph** → **Delegated permissions**.
3. Add:
   - `User.Read`
   - `Files.ReadWrite`
4. Save. For organizational accounts, an administrator may need to grant consent depending on the organization's policy.

## 4. Connect from the dashboard

1. Open https://dashboard-cafe-whcc.vercel.app and go to **Excel**.
2. Paste the Application (client) ID into the Microsoft connection field.
3. Select **Hubungkan Microsoft** and sign in to the account containing the workbook.
4. Enter the workbook filename in the search field, select the result, and click **Gunakan workbook**.
5. The dashboard reads the **Data Keuangan** worksheet. Changes made in the dashboard are queued for automatic upload; use **Sinkronkan sekarang** for an immediate read-then-write sync.

## Notes

- The workbook must be stored in the same OneDrive account that signs in to the dashboard.
- Each browser/device needs its own Microsoft sign-in and workbook selection.
- The browser keeps the MSAL sign-in cache and selected Client ID locally. The Client ID is public application metadata; no Microsoft password or client secret belongs in the repository.
- The dashboard uses the workbook as the cloud source of truth during refresh. Avoid editing the same rows simultaneously in multiple places; the latest completed sync wins.
- This is delegated access for the signed-in user. The app can only access files permitted to that Microsoft account.
