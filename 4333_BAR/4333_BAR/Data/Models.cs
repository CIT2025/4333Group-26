using System;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace _4333_BAR.Data
{
    public class Order
    {
        [Key]
        [DatabaseGenerated(DatabaseGeneratedOption.Identity)]
        public int Id { get; set; }

        [StringLength(100)]
        public string OrderCode { get; set; }

        public DateTime CreatedDate { get; set; }

        [StringLength(100)]
        public string ClientCode { get; set; }

        [StringLength(500)]
        public string Services { get; set; }

        public decimal RentalTime { get; set; }
    }
}