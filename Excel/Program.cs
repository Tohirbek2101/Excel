using System;
using System.ComponentModel;
using System.IO;
using Excel.Models;
using OfficeOpenXml;
using System.Globalization;

List<Student> students = new List<Student>();
ExcelPackage.LicenseContext = OfficeOpenXml.LicenseContext.NonCommercial;
string directoryPath = "C:\\Users\\User\\Desktop\\Yangi";
string filePath = Path.Combine(directoryPath, "fixed_attendance.xlsx");
FileInfo fileInfo = new FileInfo(filePath);
using (ExcelPackage package = new ExcelPackage(fileInfo))
{
    var worksheet = package.Workbook.Worksheets[0];
    int rowCount = worksheet.Dimension.Rows;
    int colCount = worksheet.Dimension.Columns;
    for (int row = 2; row <= rowCount; row++) 
    {
        var student = new Student();
        student.Name = worksheet.Cells[row, 1].Value?.ToString();
        student.Email = worksheet.Cells[row, 2].Value?.ToString();
        var kirishText = worksheet.Cells[row, 3].Value?.ToString();

        if (DateTime.TryParseExact(
            kirishText,
            "dd.MM.yyyy hh:mm:ss tt",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            out DateTime kirishVaqti))
        {
            student.KirishVaqti = kirishVaqti;
        }

        /*if (worksheet.Cells[row, 3].Value != null)
        {
            student.KirishVaqti = worksheet.Cells[row, 3].GetValue<DateTime>();
        }*/
        //if (DateTime.TryParse(worksheet.Cells[row, 3].Value?.ToString(), out DateTime kirishVaqti))
        //   student.KirishVaqti = kirishVaqti;

        var tugashText = worksheet.Cells[row, 4].Value?.ToString();
        if (DateTime.TryParseExact(
            tugashText,
            "dd.MM.yyyy hh:mm:ss tt",
            CultureInfo.InvariantCulture,
            DateTimeStyles.None,
            out DateTime tugashVaqti))
        {
            student.TugashVaqti = tugashVaqti;
        }
        /*if (DateTime.TryParse(worksheet.Cells[row, 4].Value?.ToString(), out DateTime tugashVaqti))
            student.TugashVaqti = tugashVaqti;*/
        student.QatnashganVaqti= Convert.ToInt32(worksheet.Cells[row, 5].Value);
         /*if (DateTime.TryParse(worksheet.Cells[row, 5].Value?.ToString(), out DateTime qatnashganVaqti))
         student.QatnashganVaqti = qatnashganVaqti;*/
        students.Add(student);
    }
    /*foreach (var student in students)
    {
        Console.WriteLine($"Name: {student.Name}, Email: {student.Email}, KirishVaqti: {student.KirishVaqti}, TugashVaqti: {student.TugashVaqti}, QatnashganVaqti: {student.QatnashganVaqti}");
    }*/

    var filteredStudents = students
    .GroupBy(s => s.Name)
    .Select(g => new Student
    {
        Name = g.Key,
        Email = g.First().Email,              // birinchi email
        KirishVaqti = g.Min(x => x.KirishVaqti), // eng birinchi kirish
        TugashVaqti = g.Max(x => x.TugashVaqti), // eng oxirgi chiqish
        QatnashganVaqti = g.Sum(x => x.QatnashganVaqti) // YIG‘INDI
    })
    .ToList();
    foreach (var student in filteredStudents)
    {
        Console.WriteLine($"Name: {student.Name}, Email: {student.Email}, KirishVaqti: {student.KirishVaqti}, TugashVaqti: {student.TugashVaqti}, QatnashganVaqti: {student.QatnashganVaqti}");
    }

}
