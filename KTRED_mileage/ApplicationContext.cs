using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
//using Microsoft.EntityFrameworkCore;
using System.Data.Entity;

namespace KTRED_mileage
{
    public class ApplicationContext : DbContext
    {
        public DbSet<Trolleybus> Trolleybuses { get; set; }
        public ApplicationContext() : base("DefaultConnection") { }
        //protected override void OnConfiguring(DbContextOptionsBuilder optionsBuilder)
        //{
        //    optionsBuilder.UseSqlite("Data Source=KTRED_mileage.db");
        //}
    }
}
