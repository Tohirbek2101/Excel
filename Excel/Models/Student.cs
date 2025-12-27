using Microsoft.VisualBasic;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Data;

namespace Excel.Models
{
    public class Student
    {
        public string Name { get; set; }
        public string Email { get; set; }
        public DateTime KirishVaqti { get; set; }
        public DateTime TugashVaqti { get; set; }
        public int QatnashganVaqti { get; set; }

    }
}
