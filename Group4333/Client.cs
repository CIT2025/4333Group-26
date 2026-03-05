using System.ComponentModel.DataAnnotations;

namespace Group4333
{
    public class Client
    {
        [Key]
        public int Id { get; set; }

        public int ClientCode { get; set; }
        public string Fio { get; set; }
        public string Login { get; set; }
        public string Position { get; set; }
    }
}