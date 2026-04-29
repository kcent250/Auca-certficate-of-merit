using Microsoft.EntityFrameworkCore;
using CertificateApp.Models;

namespace CertificateApp.Data
{
    public class AppDbContext : DbContext
    {
        public AppDbContext(DbContextOptions<AppDbContext> options) : base(options) { }

        public DbSet<CertificateOfAttendance> CertificateOfAttendance => Set<CertificateOfAttendance>();

        protected override void OnModelCreating(ModelBuilder modelBuilder)
        {
            // The table has no primary key defined in the schema.
            // We tell EF to use StudentID + StudentName as a composite key.
            modelBuilder.Entity<CertificateOfAttendance>()
                .HasKey(c => new { c.StudentID, c.StudentName });
        }
    }
}
