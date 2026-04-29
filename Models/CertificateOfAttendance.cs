namespace CertificateApp.Models
{
    public class CertificateOfAttendance
    {
        public string?   StudentName  { get; set; }
        public DateTime? BornDate     { get; set; }
        public string?   StudentID    { get; set; }
        public string?   StudiedFrom  { get; set; }
        public string?   StudiedTo    { get; set; }
        public string?   Year         { get; set; }
        public string?   Faculty      { get; set; }
        public string?   Major        { get; set; }
        public string?   AcademicYear { get; set; }
        public string?   ApprovedBy   { get; set; }
        public string?   Comment      { get; set; }
        public string?   Status       { get; set; }
    }

    public class SearchViewModel
    {
        public string?                     SearchTerm   { get; set; }
        public string?                     SearchType   { get; set; }  // "name" | "id"
        public List<CertificateOfAttendance> Results    { get; set; } = new();
        public CertificateOfAttendance?    Selected     { get; set; }
    }
}
