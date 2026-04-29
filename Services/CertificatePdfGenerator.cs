using CertificateApp.Models;
using Microsoft.AspNetCore.Hosting;
using QRCoder;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace CertificateApp.Services;

public interface ICertificatePdfGenerator
{
    byte[] Generate(CertificateOfAttendance record, DateTime issueDate);
}

public class CertificatePdfGenerator : ICertificatePdfGenerator
{
    private readonly IWebHostEnvironment _environment;

    public CertificatePdfGenerator(IWebHostEnvironment environment)
    {
        _environment = environment;
    }

    public byte[] Generate(CertificateOfAttendance record, DateTime issueDate)
    {
        QuestPDF.Settings.License = LicenseType.Community;

        var qrPayload = $"AUCA-CERT|ID:{record.StudentID}|Name:{record.StudentName}|Year:{record.Year}|Issued:{issueDate:yyyy-MM-dd}";
        var qrCodeImage = CreateQrCode(qrPayload);
        var bornDate = record.BornDate?.ToString("MMMM dd, yyyy") ?? "—";
        var validity = string.IsNullOrWhiteSpace(record.AcademicYear) ? "—" : record.AcademicYear;
        var approvedBy = string.IsNullOrWhiteSpace(record.ApprovedBy) ? "Eng. Nsengiyumva Juvenal" : record.ApprovedBy;
        var studiedTo = string.IsNullOrWhiteSpace(record.StudiedTo) || record.StudiedTo == "Date" ? "Date" : record.StudiedTo;
        var studentName = string.IsNullOrWhiteSpace(record.StudentName) ? "—" : record.StudentName;
        var studentId = string.IsNullOrWhiteSpace(record.StudentID) ? "—" : record.StudentID;
        var studiedFrom = string.IsNullOrWhiteSpace(record.StudiedFrom) ? "—" : record.StudiedFrom;
        var year = string.IsNullOrWhiteSpace(record.Year) ? "—" : record.Year;
        var faculty = string.IsNullOrWhiteSpace(record.Faculty) ? "—" : record.Faculty;
        var major = string.IsNullOrWhiteSpace(record.Major) ? "—" : record.Major;
        var academicYear = string.IsNullOrWhiteSpace(record.AcademicYear) ? "—" : record.AcademicYear;
        var logoImage = TryReadLogoImage();

        return Document.Create(container =>
        {
            container.Page(page =>
            {
                page.Size(PageSizes.A4);
                page.MarginVertical(36);
                page.MarginHorizontal(46);
                page.DefaultTextStyle(x => x.FontFamily("Times New Roman").FontSize(12).LineHeight(1.35f));

                page.Content().Column(col =>
                {
                    col.Item().Row(header =>
                    {
                        header.ConstantItem(58).Height(58).AlignMiddle().Element(e =>
                        {
                            if (logoImage is not null)
                                e.Image(logoImage).FitArea();
                            else
                                e.AlignCenter().AlignMiddle().Text("AUCA").Bold().FontSize(12);
                        });

                        header.RelativeItem().PaddingLeft(10).Column(info =>
                        {
                            info.Item().Text("Directorate for Admissions and Academic Records").Bold().FontSize(12);
                            info.Item().PaddingTop(2).Text("Mobile Phone : (+250)724 796 996 / 724 474 805 / 788 473 035").FontSize(10);
                            info.Item().PaddingTop(1).Text("Email: registrar@auca.ac.rw,  ||  juvenal.nsengiyumva@auca.ac.rw").FontSize(10);
                        });
                    });

                    col.Item().PaddingTop(12).AlignRight().Text($"Kigali, {issueDate:MMMM dd, yyyy}").FontSize(11);

                    col.Item().PaddingTop(20).AlignCenter().Text("CERTIFICATE OF GOOD STANDING").Bold().FontSize(17);
                    col.Item().PaddingTop(16).Text($"I, the undersigned, {approvedBy}, Director for Admissions and Academic Records");
                    col.Item().Text("of the Adventist University of Central Africa, hereby certify that:");

                    col.Item().PaddingTop(10).Text($"{studentName},").Bold();
                    col.Item().PaddingTop(8).Text($"Born on {bornDate}");
                    col.Item().Text($"has been a regular student of this University, registered under ID No. {studentId},");
                    col.Item().Text($"From {studiedFrom} to {studiedTo}.");
                    col.Item().PaddingTop(2).Text($"Year: {year}");
                    col.Item().Text($"Faculty: {faculty}");
                    col.Item().Text($"Major: {major}");
                    col.Item().Text($"Academic year: {academicYear}");
                    col.Item().Text($"Validity: {validity}");

                    if (!string.IsNullOrWhiteSpace(record.Comment))
                        col.Item().PaddingTop(8).Text(record.Comment).Italic();

                    col.Item().PaddingTop(12).Text("This certificate is issued for any legal or administrative purpose it may serve.");

                    col.Item().PaddingTop(28).Row(row =>
                    {
                        row.RelativeItem().Column(left =>
                        {
                            left.Item().Width(74).Height(74).Image(qrCodeImage);
                            left.Item().PaddingTop(4).Text("Scan to verify validity").FontSize(9);
                        });

                        row.RelativeItem().AlignRight().Column(right =>
                        {
                            right.Item().PaddingTop(30).Text("________________________________________").AlignRight();
                            right.Item().Text(approvedBy).Bold().AlignRight();
                            right.Item().Text("Director for Admissions and Academic Records").AlignRight().FontSize(10);
                            right.Item().Text("Adventist University of Central Africa").AlignRight().FontSize(10);
                        });
                    });
                });
            });
        }).GeneratePdf();
    }

    private static byte[] CreateQrCode(string payload)
    {
        using var qrGenerator = new QRCodeGenerator();
        using var qrData = qrGenerator.CreateQrCode(payload, QRCodeGenerator.ECCLevel.Q);
        var qrCode = new PngByteQRCode(qrData);
        return qrCode.GetGraphic(8);
    }

    private byte[]? TryReadLogoImage()
    {
        var logoPath = Path.Combine(_environment.WebRootPath, "images", "auca-logo.png");
        if (!File.Exists(logoPath))
            return null;

        return File.ReadAllBytes(logoPath);
    }
}
