# AUCA – Certificate of Good Standing Web Application

An ASP.NET Core 8 MVC web application that lets staff search the
`CertificateOfAttendance` SQL table and generate a print-ready
**Certificate of Good Standing** matching the official AUCA template.

---

## Prerequisites

- .NET 8 SDK (https://dotnet.microsoft.com/download)
- SQL Server 2016+ (any edition)

---

## Quick Start

### 1. Configure your connection string in appsettings.json:

```json
{
  "ConnectionStrings": {
    "DefaultConnection": "Server=YOUR_SERVER;Database=YOUR_DB;User Id=YOUR_USER;Password=YOUR_PASS;TrustServerCertificate=True;"
  }
}
```

For Windows Authentication:
`Server=.\SQLEXPRESS;Database=YourDb;Integrated Security=True;TrustServerCertificate=True;`

### 2. Run

```bash
cd CertificateApp
dotnet run
```

Open https://localhost:5001

---

## How It Works

- `/`  →  Search by Student Name or Student ID
- `/Certificate/Preview?studentId=XXX`  →  Print-ready certificate
- `/Certificate/DownloadPdf?studentId=XXX`  →  Direct server-generated PDF
- `/Certificate/GenerateQr?text=XXX`  →  QR code PNG for verification

---

## Project Structure

```
CertificateApp/
├── Controllers/CertificateController.cs   # Search, Preview, QR
├── Data/AppDbContext.cs                   # EF Core DbContext
├── Models/CertificateOfAttendance.cs      # Table model + ViewModel
├── Views/Certificate/Index.cshtml         # Search form + results
├── Views/Certificate/Preview.cshtml       # Printable certificate
├── Views/Shared/_Layout.cshtml            # Site shell
├── wwwroot/css/site.css                   # Portal UI styles
├── wwwroot/css/certificate.css            # Certificate + print styles
├── wwwroot/js/site.js
├── Program.cs
├── appsettings.json
└── CertificateApp.csproj
```

## Adding the Real AUCA Logo

Replace the `.cert-emblem` div in Preview.cshtml with:
```html
<img src="/images/auca-logo.png" class="cert-logo-img" alt="AUCA"/>
```
Place the PNG at wwwroot/images/auca-logo.png.
The same `wwwroot/images/auca-logo.png` is also used automatically in generated PDFs.

## Printing / PDF Export

Open any certificate and either:
- click **Download PDF** for a server-generated A4 document, or
- click **Print** to use browser print dialog (Save as PDF).

## NuGet Packages

- Microsoft.EntityFrameworkCore.SqlServer – SQL Server via EF Core
- QRCoder – QR code image generation for certificate verification
