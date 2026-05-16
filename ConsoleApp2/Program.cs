using System;
using System.Collections.Generic;
using System.Linq;
using System.IO;
using System.Globalization;
using OfficeOpenXml;

// Abituriyent klassi (OtasiningIsmi o'chirilgan)
class Abituriyent
{
    public string IsmFamiliya { get; set; }
    public string Viloyat { get; set; }
    public string Yonalish { get; set; }
    public DateTime TugilganSana { get; set; }
    public string TelefonRaqam { get; set; }
    public bool YotoqxonaEhtiyoji { get; set; }
}

class Program
{
    const string MAHALLIY_HUDUD = "Toshkent sh";
    const string OUTPUT_FOLDER = "Talaba2023";
    const string ALL_STUDENTS_FILE = "barcha_abituriyentlar.txt";
    const string DORM_STUDENTS_FILE = "yotoqxona_muhtojlar.txt";

    static void Main()
    {
        try
        {
            ExcelPackage.LicenseContext = LicenseContext.NonCommercial;
        }
        catch { }
        Console.OutputEncoding = System.Text.Encoding.UTF8;

        List<Abituriyent> abituriyentlar = new List<Abituriyent>();

        // Menyuni ko'rsatish
        while (true)
        {
            Console.WriteLine("\n======= ABITURIYENTLAR BOSHQARISH TIZIMI =======");
            Console.WriteLine("1. Konsol orqali abituriyent kiritish");
            Console.WriteLine("2. Excel fayldan import qilish");
            Console.WriteLine("3. Chiqish");
            Console.Write("\nTanlang (1-3): ");

            string tanlov = Console.ReadLine() ?? "3";

            if (tanlov == "1")
            {
                abituriyentlar = KiritAbituryentlarManual();
            }
            else if (tanlov == "2")
            {
                abituriyentlar = ImportExcelFayldan();
            }
            else if (tanlov == "3")
            {
                Console.WriteLine("Dastur tugatildi.");
                return;
            }
            else
            {
                Console.WriteLine("❌ Noto'g'ri tanlov!");
                continue;
            }

            if (abituriyentlar.Count == 0)
            {
                Console.WriteLine("Hech qanday abituriyent kiritilmadi.");
                continue;
            }

            // 2. LINQ orqali saralash
            var saralangan = abituriyentlar
                .OrderBy(a => a.Yonalish)
                .ThenBy(a => a.IsmFamiliya)
                .ToList();

            // 3. Saralangan ma'lumotlarni faylga yozing
            SaralganlarniYozing(saralangan);

            // 4. Fayldan o'qib yotoqxonaga muhtojlarni filtrlab olish va saqlanish
            YotoqxonaEhtiyojlilariniSaqla(saralangan);

            Console.WriteLine("\n✓ Dastur muaffaqiyatli yakunlandi!");

            Console.Write("\nYana qoshmoqchimisiz? (ha/yo'q): ");
            string javob = Console.ReadLine()?.ToLower() ?? "yo'q";
            if (javob != "ha" && javob != "h")
                break;

            abituriyentlar.Clear();
        }
    }

    static List<Abituriyent> KiritAbituryentlarManual()
    {
        List<Abituriyent> abituriyentlar = new List<Abituriyent>();
        bool davom = true;

        while (davom)
        {
            Abituriyent student = KiritAbituryent();
            if (student != null)
            {
                abituriyentlar.Add(student);
                Console.Write("\nYna abituriyent qo'shasizmi? (ha/yo'q): ");
                string javob = Console.ReadLine()?.ToLower() ?? "yo'q";
                davom = (javob == "ha" || javob == "h");
            }
            else
            {
                davom = false;
            }
        }

        return abituriyentlar;
    }

    static List<Abituriyent> ImportExcelFayldan()
    {
        List<Abituriyent> abituriyentlar = new List<Abituriyent>();

        try
        {
            Console.Write("\nExcel fayli nomini kiriting (.xlsx): ");
            string excelFile = Console.ReadLine() ?? "";

            if (string.IsNullOrWhiteSpace(excelFile))
            {
                Console.WriteLine("❌ Fayli nomi bo'sh bo'lishi kerak.");
                return abituriyentlar;
            }

            if (!File.Exists(excelFile))
            {
                Console.WriteLine($"❌ '{excelFile}' fayli topilmadi.");
                return abituriyentlar;
            }

            using (var package = new ExcelPackage(new FileInfo(excelFile)))
            {
                var worksheet = package.Workbook.Worksheets.FirstOrDefault();
                if (worksheet == null)
                {
                    Console.WriteLine("❌ Excel faylida hech qanday sheet topilmadi.");
                    return abituriyentlar;
                }

                // Ustunlar: 1=IsmFamiliya, 2=Viloyat, 3=Yonalish, 4=TugilganSana, 5=TelefonRaqam
                int rowCount = worksheet.Dimension?.Rows ?? 0;

                if (rowCount < 2)
                {
                    Console.WriteLine("❌ Excel faylida ma'lumot yo'q.");
                    return abituriyentlar;
                }

                // Birinchi qatordagi sarlavhalar tekshirish
                string header1 = worksheet.Cells[1, 1].Value?.ToString() ?? "";
                string header2 = worksheet.Cells[1, 2].Value?.ToString() ?? "";
                string header3 = worksheet.Cells[1, 3].Value?.ToString() ?? "";
                string header4 = worksheet.Cells[1, 4].Value?.ToString() ?? "";
                string header5 = worksheet.Cells[1, 5].Value?.ToString() ?? "";

                Console.WriteLine($"\n📊 Excel Sarlavhalari: {header1}, {header2}, {header3}, {header4}, {header5}");

                // Ma'lumotlarni o'qish (2-qatordan boshlanib)
                for (int row = 2; row <= rowCount; row++)
                {
                    string ismFamiliya = worksheet.Cells[row, 1].Value?.ToString() ?? "";
                    string viloyat = worksheet.Cells[row, 2].Value?.ToString() ?? "";
                    string yonalish = worksheet.Cells[row, 3].Value?.ToString() ?? "";
                    string sanaTekst = worksheet.Cells[row, 4].Value?.ToString() ?? "";
                    string telefonRaqam = worksheet.Cells[row, 5].Value?.ToString() ?? "";

                    if (string.IsNullOrWhiteSpace(ismFamiliya) || string.IsNullOrWhiteSpace(viloyat))
                        continue;

                    DateTime tugilganSana = new DateTime();
                    if (!DateTime.TryParseExact(sanaTekst, "dd.MM.yyyy",
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out tugilganSana))
                    {
                        // Agar Excel tabelda sana boshqacha formatda bo'lsa, uni o'qishga harakat qilamiz
                        if (DateTime.TryParse(sanaTekst, out tugilganSana))
                        {
                            // Muvaffaqiyatli o'qildi
                        }
                        else
                        {
                            Console.WriteLine($"⚠️ {row}-qatorda sana noto'g'ri: {sanaTekst}");
                            continue;
                        }
                    }

                    bool yotoqxonaEhtiyoji = (viloyat.ToLower() != MAHALLIY_HUDUD.ToLower());

                    abituriyentlar.Add(new Abituriyent
                    {
                        IsmFamiliya = ismFamiliya,
                        Viloyat = viloyat,
                        Yonalish = yonalish,
                        TugilganSana = tugilganSana,
                        TelefonRaqam = telefonRaqam,
                        YotoqxonaEhtiyoji = yotoqxonaEhtiyoji
                    });
                }

                Console.WriteLine($"\n✓ Excel fayldan {abituriyentlar.Count} ta abituriyent import qilindi.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"❌ Excel import xatosi: {ex.Message}");
        }

        return abituriyentlar;
    }

    static Abituriyent KiritAbituryent()
    {
        Console.WriteLine("\n--- Abituriyent ma'lumotlarini kiriting ---");

        // FISH (Familya Ism) - bir inputda (OtasiningIsmi yo'q)
        string fish = KiritString("FAMILYA ISM (F.I.) ko'rinishida kiriting: ",
                                  "FAMILYA ISM to'liq bo'lishi kerak (kamida 2 ta so'z bo'lishi kerak).");
        if (fish == null) return null;

        // FISH ni ikkita qismga bo'lish
        var fishQismlari = fish.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
        if (fishQismlari.Length < 2)
        {
            Console.WriteLine("❌ Xato: Familya va Ism to'liq bo'lishi kerak.");
            return null;
        }

        string familya = fishQismlari[0];
        string ism = fishQismlari[1];
        string ismFamiliya = $"{ism} {familya}";

        // VILOYAT
        string viloyat = KiritString("VILOYAT: ", "VILOYAT to'liq bo'lishi kerak.");
        if (viloyat == null) return null;

        // YO'NALISH
        string yonalish = KiritString("YO'NALISH: ", "YO'NALISH to'liq bo'lishi kerak.");
        if (yonalish == null) return null;

        // TUG'ILGAN SANA (kun.oy.yil)
        DateTime tugilganSana = new DateTime();
        while (true)
        {
            Console.Write("TUG'ILGAN SANA (kun.oy.yil, masalan: 15.03.2005): ");
            string sanaTekst = Console.ReadLine() ?? "";

            if (DateTime.TryParseExact(sanaTekst, "dd.MM.yyyy",
                CultureInfo.InvariantCulture, DateTimeStyles.None, out tugilganSana))
            {
                break;
            }
            else
            {
                Console.WriteLine("❌ Xato: Noto'g'ri sana formati. Iltimos, kun.oy.yil formatidan foydalaning (masalan: 15.03.2005)");
            }
        }

        // TELEFON RAQAM
        string telefonRaqam = KiritString("TELEFON RAQAM: ", "TELEFON RAQAM to'liq bo'lishi kerak.");
        if (telefonRaqam == null) return null;

        // Yotoqxona ehtiyoji avtomatik hisoblash
        bool yotoqxonaEhtiyoji = (viloyat.ToLower() != MAHALLIY_HUDUD.ToLower());

        Abituriyent student = new Abituriyent
        {
            IsmFamiliya = ismFamiliya,
            Viloyat = viloyat,
            Yonalish = yonalish,
            TugilganSana = tugilganSana,
            TelefonRaqam = telefonRaqam,
            YotoqxonaEhtiyoji = yotoqxonaEhtiyoji
        };

        Console.WriteLine($"✓ Talaba qo'shildi. Yotoqxona ehtiyoji: {(yotoqxonaEhtiyoji ? "HA" : "YO'Q")}");
        return student;
    }

    static string KiritString(string sorish, string xatoXabari)
    {
        while (true)
        {
            Console.Write(sorish);
            string input = Console.ReadLine() ?? "";

            if (string.IsNullOrWhiteSpace(input))
            {
                Console.WriteLine($"❌ Xato: {xatoXabari}");
                continue;
            }

            return input;
        }
    }

    static void SaralganlarniYozing(List<Abituriyent> abituriyentlar)
    {
        try
        {
            using (StreamWriter writer = new StreamWriter(ALL_STUDENTS_FILE, false, System.Text.Encoding.UTF8))
            {
                // Yo'nalish bo'yicha gruplash
                var grouped = abituriyentlar.GroupBy(a => a.Yonalish).OrderBy(g => g.Key);

                foreach (var yonalishGroup in grouped)
                {
                    // Yo'nalish boshlig'i
                    writer.WriteLine($"\n{'═'} {yonalishGroup.Key.ToUpper()} {'═'}");

                    // Jadval sarlavhasi
                    writer.WriteLine("╔════════════════════════════╦══════════════════╦════════════════════╗");
                    writer.WriteLine("║ ISM VA FAMILIYA            ║ VILOYAT          ║ TELEFON RAQAM      ║");
                    writer.WriteLine("╠════════════════════════════╬══════════════════╬════════════════════╣");

                    // Ism familiya bo'yicha alifbo tartibida saralash
                    var sorted = yonalishGroup.OrderBy(a => a.IsmFamiliya).ToList();

                    foreach (var student in sorted)
                    {
                        string line = string.Format("║ {0,-26} ║ {1,-16} ║ {2,-18} ║",
                            student.IsmFamiliya.Length > 26 ? student.IsmFamiliya.Substring(0, 26) : student.IsmFamiliya,
                            student.Viloyat.Length > 16 ? student.Viloyat.Substring(0, 16) : student.Viloyat,
                            student.TelefonRaqam.Length > 18 ? student.TelefonRaqam.Substring(0, 18) : student.TelefonRaqam);
                        writer.WriteLine(line);
                    }

                    writer.WriteLine("╚════════════════════════════╩══════════════════╩════════════════════╝");
                }

                writer.WriteLine($"\n\nJAMI ABITURIYENTLAR: {abituriyentlar.Count}");
            }
            Console.WriteLine($"\n✓ Saralangan abituriyentlar '{ALL_STUDENTS_FILE}' fayliga saqland. Jami: {abituriyentlar.Count}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"❌ Fayl yozishda xato: {ex.Message}");
        }
    }

    static void YotoqxonaEhtiyojlilariniSaqla(List<Abituriyent> abituriyentlar)
    {
        try
        {
            // Kiritilgan ro'yxatdan yotoqxona muhtoj talabalarni filtrlab olish
            var dormStudents = abituriyentlar
                .Where(a => a.YotoqxonaEhtiyoji)
                .OrderBy(a => a.Yonalish)
                .ThenBy(a => a.IsmFamiliya)
                .ToList();

            // Papka yaratish
            if (!Directory.Exists(OUTPUT_FOLDER))
            {
                Directory.CreateDirectory(OUTPUT_FOLDER);
            }

            // Jadval ko'rinishida saqlanish
            string outputPath = Path.Combine(OUTPUT_FOLDER, DORM_STUDENTS_FILE);
            using (StreamWriter writer = new StreamWriter(outputPath, false, System.Text.Encoding.UTF8))
            {
                // Yo'nalish bo'yicha gruplash
                var grouped = dormStudents.GroupBy(a => a.Yonalish).OrderBy(g => g.Key);

                foreach (var yonalishGroup in grouped)
                {
                    // Yo'nalish boshlig'i
                    writer.WriteLine($"\n{'═'} {yonalishGroup.Key.ToUpper()} {'═'}");

                    // Jadval sarlavhasi
                    writer.WriteLine("╔════════════════════════════╦══════════════════╦════════════════════╗");
                    writer.WriteLine("║ ISM VA FAMILIYA            ║ VILOYAT          ║ TELEFON RAQAM      ║");
                    writer.WriteLine("╠════════════════════════════╬══════════════════╬════════════════════╣");

                    // Ism familiya bo'yicha alifbo tartibida saralash
                    var sorted = yonalishGroup.OrderBy(a => a.IsmFamiliya).ToList();

                    foreach (var student in sorted)
                    {
                        string line = string.Format("║ {0,-26} ║ {1,-16} ║ {2,-18} ║",
                            student.IsmFamiliya.Length > 26 ? student.IsmFamiliya.Substring(0, 26) : student.IsmFamiliya,
                            student.Viloyat.Length > 16 ? student.Viloyat.Substring(0, 16) : student.Viloyat,
                            student.TelefonRaqam.Length > 18 ? student.TelefonRaqam.Substring(0, 18) : student.TelefonRaqam);
                        writer.WriteLine(line);
                    }

                    writer.WriteLine("╚════════════════════════════╩══════════════════╩════════════════════╝");
                }

                writer.WriteLine($"\n\nJAMI YOTOQXONA MUHTOJ TALABALAR: {dormStudents.Count}");
            }

            Console.WriteLine($"\n✓ Yotoqxona muhtoj {dormStudents.Count} ta talaba '{Path.Combine(OUTPUT_FOLDER, DORM_STUDENTS_FILE)}' fayliga saqland.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"❌ Yotoqxona muhtojlarini saqlashda xato: {ex.Message}");
        }
    }
}
