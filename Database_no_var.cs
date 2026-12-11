using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace ConsoleApp11
{
    public class Database
    {
        public List<Animal> Animals { get; set; } = new List<Animal>();
        public List<Customers> Customers { get; set; } = new List<Customers>();
        public List<Sells> Sells { get; set; } = new List<Sells>();

        // ---------- 1. Чтение из Excel ----------
        // Названия листов и порядок колонок сверь со своим файлом
        public void Load(string path)
        {
            if (!File.Exists(path))
                throw new Exception("Файл '" + path + "' не найден");

            using (FileStream fs = new FileStream(path, FileMode.Open, FileAccess.Read))
            {
                IWorkbook wb = WorkbookFactory.Create(fs);

            Animals.Clear();
            Customers.Clear();
            Sells.Clear();

            // --- Животные: Id, Вид, Порода ---
            ISheet sheet = wb.GetSheet("Животные");
            if (sheet == null) throw new Exception("В файле нет листа 'Животные'");
            for (int i = 1; i <= sheet.LastRowNum; i++)      // с 1: нулевая строка это заголовки
            {
                IRow row = sheet.GetRow(i);
                if (row == null) continue;
                try
                {
                    int id = (int)row.GetCell(0).NumericCellValue;
                    string form = row.GetCell(1).ToString();
                    string breed = row.GetCell(2).ToString();
                    Animals.Add(new Animal(id, form, breed));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Животные, строка " + (i + 1) + " пропущена: " + ex.Message);
                }
            }

            // --- Покупатели: Id, Имя, Возраст, Город ---
            sheet = wb.GetSheet("Покупатели");
            if (sheet == null) throw new Exception("В файле нет листа 'Покупатели'");
            for (int i = 1; i <= sheet.LastRowNum; i++)
            {
                IRow row = sheet.GetRow(i);
                if (row == null) continue;
                try
                {
                    int id = (int)row.GetCell(0).NumericCellValue;
                    string name = row.GetCell(1).ToString();
                    int age = (int)row.GetCell(2).NumericCellValue;
                    string city = row.GetCell(3).ToString();
                    Customers.Add(new Customers(id, name, age, city));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Покупатели, строка " + (i + 1) + " пропущена: " + ex.Message);
                }
            }

            // --- Продажи: Id, IdЖивотного, IdПокупателя, Дата, Сумма ---
            sheet = wb.GetSheet("Продажи");
            if (sheet == null) throw new Exception("В файле нет листа 'Продажи'");
            for (int i = 1; i <= sheet.LastRowNum; i++)
            {
                IRow row = sheet.GetRow(i);
                if (row == null) continue;
                try
                {
                    int id = (int)row.GetCell(0).NumericCellValue;
                    int idAnimal = (int)row.GetCell(1).NumericCellValue;
                    int idCustomer = (int)row.GetCell(2).NumericCellValue;
                    DateTime date = DateTime.FromOADate(row.GetCell(3).NumericCellValue);
                    decimal money = (decimal)row.GetCell(4).NumericCellValue;
                    Sells.Add(new Sells(id, idAnimal, idCustomer, date, money));
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Продажи, строка " + (i + 1) + " пропущена: " + ex.Message);
                }
            }
            }
        }

        // ---------- 6. Сохранение в Excel ----------
        public void Save(string path)
        {
            IWorkbook wb;
            if (path.EndsWith(".xls", StringComparison.OrdinalIgnoreCase))
                wb = new HSSFWorkbook();
            else
                wb = new XSSFWorkbook();

            ICellStyle dateStyle = wb.CreateCellStyle();
            dateStyle.DataFormat = wb.CreateDataFormat().GetFormat("dd.MM.yyyy");

            // --- Животные ---
            ISheet sheet = wb.CreateSheet("Животные");
            IRow head = sheet.CreateRow(0);
            head.CreateCell(0).SetCellValue("Id");
            head.CreateCell(1).SetCellValue("Вид");
            head.CreateCell(2).SetCellValue("Порода");
            int r = 1;
            foreach (Animal a in Animals)
            {
                IRow row = sheet.CreateRow(r);
                row.CreateCell(0).SetCellValue(a.Id);
                row.CreateCell(1).SetCellValue(a.Form);
                row.CreateCell(2).SetCellValue(a.Breed);
                r++;
            }

            // --- Покупатели ---
            sheet = wb.CreateSheet("Покупатели");
            head = sheet.CreateRow(0);
            head.CreateCell(0).SetCellValue("Id");
            head.CreateCell(1).SetCellValue("Имя");
            head.CreateCell(2).SetCellValue("Возраст");
            head.CreateCell(3).SetCellValue("Город");
            r = 1;
            foreach (Customers c in Customers)
            {
                IRow row = sheet.CreateRow(r);
                row.CreateCell(0).SetCellValue(c.Id);
                row.CreateCell(1).SetCellValue(c.Name);
                row.CreateCell(2).SetCellValue(c.Age);
                row.CreateCell(3).SetCellValue(c.City);
                r++;
            }

            // --- Продажи ---
            sheet = wb.CreateSheet("Продажи");
            head = sheet.CreateRow(0);
            head.CreateCell(0).SetCellValue("Id");
            head.CreateCell(1).SetCellValue("IdЖивотного");
            head.CreateCell(2).SetCellValue("IdПокупателя");
            head.CreateCell(3).SetCellValue("Дата");
            head.CreateCell(4).SetCellValue("Сумма");
            r = 1;
            foreach (Sells s in Sells)
            {
                IRow row = sheet.CreateRow(r);
                row.CreateCell(0).SetCellValue(s.Id);
                row.CreateCell(1).SetCellValue(s.IdAnimal);
                row.CreateCell(2).SetCellValue(s.IdCustomer);
                ICell dateCell = row.CreateCell(3);
                dateCell.SetCellValue(s.Date);
                dateCell.CellStyle = dateStyle;
                row.CreateCell(4).SetCellValue((double)s.Money);
                r++;
            }

            using (FileStream fs = new FileStream(path, FileMode.Create, FileAccess.Write))
            {
                wb.Write(fs, false);
            }
        }

        // ---------- 2. Просмотр ----------
        public void Print<T>(List<T> list)
        {
            if (list.Count == 0)
            {
                Console.WriteLine("(пусто)");
                return;
            }
            foreach (T item in list)
                Console.WriteLine(item);
        }

        // ---------- 4. Добавление (Id подбирается автоматически) ----------
        public Animal AddAnimal(string form, string breed)
        {
            int id = (from a in Animals select a.Id).DefaultIfEmpty(0).Max() + 1;
            Animal item = new Animal(id, form, breed);
            Animals.Add(item);
            return item;
        }

        public Customers AddCustomer(string name, int age, string city)
        {
            int id = (from c in Customers select c.Id).DefaultIfEmpty(0).Max() + 1;
            Customers item = new Customers(id, name, age, city);   // возраст проверяется в классе
            Customers.Add(item);
            return item;
        }

        public Sells AddSell(int idAnimal, int idCustomer, DateTime date, decimal money)
        {
            bool animalExists = (from a in Animals where a.Id == idAnimal select a).Any();
            if (!animalExists)
                throw new Exception("Нет животного с Id " + idAnimal);

            bool customerExists = (from c in Customers where c.Id == idCustomer select c).Any();
            if (!customerExists)
                throw new Exception("Нет покупателя с Id " + idCustomer);

            if (money < 0)
                throw new Exception("Сумма не может быть отрицательной");

            int id = (from s in Sells select s.Id).DefaultIfEmpty(0).Max() + 1;
            Sells item = new Sells(id, idAnimal, idCustomer, date, money);
            Sells.Add(item);
            return item;
        }

        // ---------- 3. Удаление по ключу ----------
        // Вместе с животным или покупателем удаляются их продажи, чтобы не оставалось битых ссылок
        public bool RemoveAnimal(int id)
        {
            Animal item = (from a in Animals where a.Id == id select a).FirstOrDefault();
            if (item == null) return false;
            Animals.Remove(item);

            List<Sells> linked = (from s in Sells where s.IdAnimal == id select s).ToList();
            foreach (Sells s in linked)
                Sells.Remove(s);
            return true;
        }

        public bool RemoveCustomer(int id)
        {
            Customers item = (from c in Customers where c.Id == id select c).FirstOrDefault();
            if (item == null) return false;
            Customers.Remove(item);

            List<Sells> linked = (from s in Sells where s.IdCustomer == id select s).ToList();
            foreach (Sells s in linked)
                Sells.Remove(s);
            return true;
        }

        public bool RemoveSell(int id)
        {
            Sells item = (from s in Sells where s.Id == id select s).FirstOrDefault();
            if (item == null) return false;
            Sells.Remove(item);
            return true;
        }

        // ---------- 5. Запросы ----------

        // 5.1 Одна таблица, перечень: покупатели из заданного города
        public List<Customers> CustomersFromCity(string city)
        {
            IEnumerable<Customers> result = from c in Customers
                         where c.City.Equals(city, StringComparison.OrdinalIgnoreCase)
                         select c;
            return result.ToList();
        }

        // 5.2 Две таблицы, одно значение: общая сумма продаж животных заданного вида
        public decimal TotalSalesByForm(string form)
        {
            IEnumerable<decimal> sums = from s in Sells
                       join a in Animals on s.IdAnimal equals a.Id
                       where a.Form.Equals(form, StringComparison.OrdinalIgnoreCase)
                       select s.Money;
            return sums.Sum();
        }

        // 5.3.1 Три таблицы, перечень: покупки на сумму не меньше заданной
        public List<string> PurchasesFrom(decimal minMoney)
        {
            IEnumerable<Sells> result = from s in Sells
                         join a in Animals on s.IdAnimal equals a.Id
                         join c in Customers on s.IdCustomer equals c.Id
                         where s.Money >= minMoney
                         select c.Name + " (" + c.City + "): " + a.Form + ", " + a.Breed + ", "
                                + s.Date.ToString("dd.MM.yyyy") + ", " + s.Money;
            return result.ToList();
        }

        // 5.3.2 Три таблицы, одно значение: сколько животных породы X купили жители города Y
        public int CountByBreedAndCity(string breed, string city)
        {
            IEnumerable<Sells> result = from s in Sells
                         join a in Animals on s.IdAnimal equals a.Id
                         join c in Customers on s.IdCustomer equals c.Id
                         where a.Breed.Equals(breed, StringComparison.OrdinalIgnoreCase)
                            && c.City.Equals(city, StringComparison.OrdinalIgnoreCase)
                         select s;
            return result.Count();
        }
    }
}
