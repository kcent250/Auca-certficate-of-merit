using Microsoft.AspNetCore.Mvc;
using Microsoft.EntityFrameworkCore;
using CertificateApp.Data;
using CertificateApp.Models;
using CertificateApp.Services;
using QRCoder;

namespace CertificateApp.Controllers
{
    public class CertificateController : Controller
    {
        private readonly AppDbContext _db;
        private readonly ILogger<CertificateController> _logger;
        private readonly ICertificatePdfGenerator _pdfGenerator;

        public CertificateController(
            AppDbContext db,
            ILogger<CertificateController> logger,
            ICertificatePdfGenerator pdfGenerator)
        {
            _db = db;
            _logger = logger;
            _pdfGenerator = pdfGenerator;
        }

        // ── GET /Certificate ─────────────────────────────────────────────
        [HttpGet]
        public IActionResult Index()
        {
            return View(new SearchViewModel());
        }

        // ── POST /Certificate/Search ──────────────────────────────────────
        [HttpPost]
        public async Task<IActionResult> Search(SearchViewModel model)
        {
            if (string.IsNullOrWhiteSpace(model.SearchTerm))
            {
                ModelState.AddModelError("", "Please enter a search term.");
                return View("Index", model);
            }

            var q = _db.CertificateOfAttendance.AsQueryable();

            if (model.SearchType == "id")
                q = q.Where(c => c.StudentID!.Contains(model.SearchTerm));
            else
                q = q.Where(c => c.StudentName!.Contains(model.SearchTerm));

            model.Results = await q.ToListAsync();

            if (!model.Results.Any())
                ModelState.AddModelError("", "No records found.");

            return View("Index", model);
        }

        // ── GET /Certificate/Preview?studentId=xxx ────────────────────────
        [HttpGet]
        public async Task<IActionResult> Preview(string studentId)
        {
            var record = await _db.CertificateOfAttendance
                .FirstOrDefaultAsync(c => c.StudentID == studentId);

            if (record == null)
                return NotFound();

            return View("Preview", record);
        }

        // ── GET /Certificate/DownloadPdf?studentId=xxx ─────────────────────
        [HttpGet]
        public async Task<IActionResult> DownloadPdf(string studentId)
        {
            var record = await _db.CertificateOfAttendance
                .FirstOrDefaultAsync(c => c.StudentID == studentId);

            if (record == null)
                return NotFound();

            var issueDate = DateTime.Now;
            var pdfBytes = _pdfGenerator.Generate(record, issueDate);
            var safeId = string.IsNullOrWhiteSpace(record.StudentID) ? "certificate" : record.StudentID.Trim();
            var fileName = $"CertificateOfGoodStanding-{safeId}.pdf";

            return File(pdfBytes, "application/pdf", fileName);
        }

        // ── GET /Certificate/GenerateQr?text=xxx ─────────────────────────
        [HttpGet]
        public IActionResult GenerateQr(string text)
        {
            try
            {
                using var qrGenerator = new QRCodeGenerator();
                var qrData   = qrGenerator.CreateQrCode(text, QRCodeGenerator.ECCLevel.Q);
                var qrCode   = new PngByteQRCode(qrData);
                var pngBytes = qrCode.GetGraphic(5);
                return File(pngBytes, "image/png");
            }
            catch (Exception ex)
            {
                _logger.LogError(ex, "QR generation failed");
                return StatusCode(500);
            }
        }
    }
}
