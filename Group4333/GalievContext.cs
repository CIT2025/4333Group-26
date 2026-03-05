using Microsoft.EntityFrameworkCore;

namespace Group4333
{
    public class GalievContext : DbContext
    {
        public DbSet<Client> Clients { get; set; }

        public GalievContext()
        {
            Database.EnsureCreated();
        }

        protected override void OnConfiguring(DbContextOptionsBuilder optionsBuilder)
        {
            optionsBuilder.UseSqlServer(@"Server=(localdb)\MSSQLLocalDB;Database=Lab3_Galiev;Trusted_Connection=True;");
        }
    }
}