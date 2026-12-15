using System.IO.Compression;
using System.Xml.Linq;
using XmlBook = Listora.Spreadsheets.PackageStyles.XmlBook;
using XmlSheet = Listora.Spreadsheets.PackageStyles.Sheet;
using XmlRange = Listora.Spreadsheets.PackageStyles.XmlRange;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Color = System.Drawing.Color;



namespace Listora.Spreadsheets
{
    // Интерфейсы для программного формирования электронных таблиц.
    public interface IApplication
    {
        ExcelVersion DefaultVersion { get; set; }
        ListoraWorkbooks Workbooks { get; }
        IWorkbook ActiveWorkbook { get; }
        IWorksheet ActiveSheet { get; }
    }

    public interface IWorkbooks : IReadOnlyList<ListoraWorkbook>
    {
        ListoraWorkbook Create();
        ListoraWorkbook Create(int worksheetsQuantity);
        ListoraWorkbook Create(string[] worksheetNames);
        ListoraWorkbook Open(string path, ExcelOpenType openType = ExcelOpenType.Automatic);
        ListoraWorkbook Open(Stream stream, ExcelOpenType openType = ExcelOpenType.Automatic);
        void Close();
    }

    public interface IWorkbook : IDisposable
    {
        ExcelVersion Version { get; set; }
        IStyles Styles { get; }
        IDataSort CreateDataSorter();
        ListoraWorksheets Worksheets { get; }
        ListoraWorksheet ActiveSheet { get; }
        int ActiveSheetIndex { get; set; }
        void Activate();
        void Protect(string password);
        void Save();
        void SaveAs(string path);
        void SaveAs(Stream stream);
        void Close();
        void Close(bool saveChanges);
        void Close(bool saveChanges, string path);
    }

    public interface IWorksheet
    {
        string Name { get; set; }
        int Index { get; }
        ListoraWorksheetRange Range { get; }
        ListoraPageSetup PageSetup { get; }
        ListoraRange UsedRange { get; }
        bool UsedRangeIncludesFormatting { get; set; }
        IRange[] Cells { get; }
        IRange[] Rows { get; }
        IRange[] Columns { get; }
        ListoraRange this[int row, int column] { get; }
        ListoraRange this[int firstRow, int firstColumn, int lastRow, int lastColumn] { get; }
        ListoraRange this[string address] { get; }
        void Activate();
        void Remove();
        void InsertRow(int row, int count = 1);
        void InsertRow(int iRowIndex, int iRowCount, ExcelInsertOptions insertOptions);
        void InsertColumn(int column, int count = 1);
        void InsertColumn(int iColumnIndex, int iColumnCount, ExcelInsertOptions insertOptions);
        void DeleteRow(int row, int count = 1);
        void DeleteColumn(int column, int count = 1);
        void HideRow(int row);
        void HideColumn(int column);
        void SetRowHeight(int row, double height);
        void SetColumnWidth(int column, double width);
        double GetRowHeight(int row);
        double GetColumnWidth(int column);
        void AutofitColumn(int column);
        void AutofitRow(int row);
        void AutofitColumns();
        void FreezePanes(int row, int column);
        void Protect(string password);
        void Unprotect(string password);
        ListoraRange FindFirst(string findValue, ExcelFindType flags);
        void SaveAs(string fileName, string separator, System.Text.Encoding encoding);
        void SaveAs(Stream stream, string separator);
        void SaveAs(Stream stream, string separator, System.Text.Encoding encoding);
    }

    public interface IRange
    {
        int Row { get; }
        int Column { get; }
        int LastRow { get; }
        int LastColumn { get; }
        int Count { get; }
        IWorksheet Worksheet { get; }
        IRange[] Cells { get; }
        IRange[] Rows { get; }
        IRange[] Columns { get; }
        IRange End { get; }
        string Address { get; }
        string AddressLocal { get; }
        string AddressGlobal { get; }
        ListoraRange this[int row, int column] { get; }
        ListoraRange this[int firstRow, int firstColumn, int lastRow, int lastColumn] { get; }
        ListoraRange this[string address] { get; }
        IRange Offset(int rowOffset, int columnOffset);
        IRange Resize(int rowSize, int columnSize);
        bool WrapText { get; set; }
        ExcelHAlign HorizontalAlignment { get; set; }
        ExcelVAlign VerticalAlignment { get; set; }
        IStyle CellStyle { get; set; }
        ListoraBorders Borders { get; }
        object Value2 { get; set; }
        string Value { get; set; }
        string Text { get; set; }
        string DisplayText { get; }
        double Number { get; set; }
        bool Boolean { get; set; }
        DateTime DateTime { get; set; }
        string Formula { get; set; }
        void SetFormula(string formula, object calculatedValue);
        string NumberFormat { get; set; }
        double RowHeight { get; set; }
        double ColumnWidth { get; set; }
        ListoraRange MergeArea { get; }
        bool IsMerged { get; }
        void SetValues(object[,] values);
        void Merge();
        void Merge(bool clearCells);
        void UnMerge();
        void Clear();
        void Clear(bool isClearFormat);
        void ClearFormulas();
        ListoraRange CopyTo(IRange destination);
        ListoraRange CopyTo(IRange destination, ExcelCopyRangeOptions options);
        ListoraRange CopyTo(int row, int column);
        ListoraRange FindFirst(string findValue, ExcelFindType flags);
        void AutofitColumns();
        void AutofitRows();
        void Group(ExcelGroupBy groupBy, bool collapsed = false);
        void BorderAround();
        void BorderAround(ExcelLineStyle lineStyle);
        void BorderInside();
        void BorderInside(ExcelLineStyle lineStyle);
        void BorderInside(ExcelLineStyle lineStyle, System.Drawing.Color color);
        void BorderInside(ExcelLineStyle lineStyle, ExcelKnownColors color);
    }

    public enum ExcelOpenType { Automatic = 6 }

    public enum ExcelInsertOptions { FormatAsBefore = 0, FormatAsAfter = 1, FormatDefault = 2 }

    public enum ExcelVersion { Excel2007 = 1, Excel2010 = 2, Excel2013 = 3, Excel2016 = 4 }

    public enum ExcelGroupBy { ByRows, ByColumns }

    public sealed class ExcelEngine : IDisposable
    {
        public ListoraApplication Excel { get; } = new ListoraApplication();

        public void Dispose() => Excel.Workbooks.Dispose();
    }

    public sealed class ListoraApplication : IApplication
    {
        internal ListoraApplication() => Workbooks = new ListoraWorkbooks(this);

        // Все поддерживаемые версии сохраняются как OOXML.
        public ExcelVersion DefaultVersion { get; set; } = ExcelVersion.Excel2016;
        public ListoraWorkbooks Workbooks { get; }
        public IWorkbook ActiveWorkbook => Workbooks.ActiveWorkbook;
        public IWorksheet ActiveSheet => ActiveWorkbook?.ActiveSheet;
    }

    public sealed class ListoraWorkbooks : IWorkbooks, IDisposable
    {
        private readonly ListoraApplication application;
        private readonly List<ListoraWorkbook> книги = new List<ListoraWorkbook>();
        private bool закрыто;

        internal ListoraWorkbooks(ListoraApplication application) => this.application = application;
        internal ListoraWorkbook ActiveWorkbook { get; private set; }
        public int Count => книги.Count;
        public ListoraWorkbook this[int index] => книги[index];
        public IEnumerator<ListoraWorkbook> GetEnumerator() => книги.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        internal void Activate(ListoraWorkbook book) => ActiveWorkbook = book;

        private bool Remove(ListoraWorkbook book)
        {
            bool removed = книги.Remove(book);
            if (ReferenceEquals(ActiveWorkbook, book))
                ActiveWorkbook = книги.LastOrDefault();
            return removed;
        }

        public ListoraWorkbook Open(string path, ExcelOpenType openType = ExcelOpenType.Automatic)
        {
            if (openType != ExcelOpenType.Automatic)
                throw new ArgumentOutOfRangeException(nameof(openType));

            path = Path.GetFullPath(path);
            return Prepare(path, Path.GetExtension(path), (книга, рабочийПуть) =>
            {
                File.Copy(path, рабочийПуть);
                File.SetAttributes(рабочийПуть, FileAttributes.Normal);
                книга.Open(рабочийПуть);
            });
        }

        public ListoraWorkbook Open(Stream stream, ExcelOpenType openType = ExcelOpenType.Automatic)
        {
            if (stream == null)
                throw new ArgumentNullException(nameof(stream));
            if (openType != ExcelOpenType.Automatic)
                throw new ArgumentOutOfRangeException(nameof(openType));

            return Prepare(null, ".xlsx", (книга, рабочийПуть) =>
            {
                using (var файл = File.Create(рабочийПуть))
                    stream.CopyTo(файл);

                книга.Open(рабочийПуть);
            });
        }

        public ListoraWorkbook Create() => Create(3);

        public ListoraWorkbook Create(int worksheetsQuantity)
        {
            if (worksheetsQuantity < 1)
                throw new ArgumentOutOfRangeException(nameof(worksheetsQuantity));

            return Create(Enumerable.Range(1, worksheetsQuantity)
                .Select(i => "Sheet" + i.ToString(CultureInfo.InvariantCulture)).ToArray());
        }

        public ListoraWorkbook Create(string[] worksheetNames)
        {
            return CreateWorkbook(null, worksheetNames);
        }

        public ListoraWorkbook Create(string path)
        {
            path = Path.GetFullPath(path);
            if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("Новые книги создаются в формате .xlsx.");

            return CreateWorkbook(path, new[] { "Sheet1" });
        }

        private ListoraWorkbook CreateWorkbook(string путь, string[] имена)
        {
            if (имена == null || имена.Length == 0 || имена.Any(string.IsNullOrWhiteSpace) ||
                имена.Distinct(StringComparer.OrdinalIgnoreCase).Count() != имена.Length)
            {
                throw new ArgumentException("Укажите уникальные непустые имена листов.", nameof(имена));
            }

            return Prepare(путь, путь == null ? ".xlsx" : Path.GetExtension(путь), (книга, рабочийПуть) =>
            {
                книга.Create(рабочийПуть);
                книга.RenameSheet(0, имена[0]);
                for (int i = 1; i < имена.Length; i++)
                    книга.CreateNewSheet(имена[i]);
                книга.SetActiveSheet(0);
            }, application.DefaultVersion);
        }

        private ListoraWorkbook Prepare(string путь, string расширение, Action<XmlBook, string> подготовить,
            ExcelVersion? version = null)
        {
            if (закрыто)
                throw new ObjectDisposedException(nameof(ListoraWorkbooks));
            if (!расширение.Equals(".xlsx", StringComparison.OrdinalIgnoreCase) &&
                !расширение.Equals(".xlsm", StringComparison.OrdinalIgnoreCase))
            {
                throw new NotSupportedException("Поддерживаются книги .xlsx и .xlsm.");
            }

            string папка = Path.Combine(Path.GetTempPath(), "svody-xlsio-" + Guid.NewGuid().ToString("N"));
            string рабочийПуть = Path.Combine(папка, "workbook" + расширение);
            Directory.CreateDirectory(папка);
            XmlBook книга = null;
            try
            {
                книга = new XmlBook();
                подготовить(книга, рабочийПуть);
                var результат = new ListoraWorkbook(книга, Remove, рабочийПуть, путь, this);
                if (version.HasValue)
                    результат.Version = version.Value;
                книги.Add(результат);
                Activate(результат);
                return результат;
            }
            catch
            {
                try { книга?.Dispose(); }
                finally { ListoraWorkbook.DeleteTemporaryCopy(рабочийПуть); }
                throw;
            }
        }

        public void Dispose()
        {
            закрыто = true;
            while (книги.Count != 0)
                книги[книги.Count - 1].Dispose();
        }

        public void Close() => ActiveWorkbook?.Close();
    }

    public sealed partial class ListoraWorkbook : IWorkbook
    {
        public ExcelVersion Version { get; set; } = ExcelVersion.Excel2016;
        private readonly XmlBook книга;
        private readonly ListoraWorkbooks workbooks;
        private readonly Func<ListoraWorkbook, bool> удалитьИзДвижка;
        private readonly string рабочийПуть;
        private string путьСохранения;
        private bool закрыта;
        internal int Generation { get; private set; }
        private readonly List<StylePatch> stylePatches = new List<StylePatch>();
        private readonly Dictionary<string, (int Top, int Left, int Bottom, int Right)> pendingBounds =
            new Dictionary<string, (int, int, int, int)>(StringComparer.OrdinalIgnoreCase);

        internal void Patch(StylePatch patch)
        {
            EnsureStyleFile();
            stylePatches.Add(patch);
            if (PackageStyles.IsPagePatch(patch.Property) ||
                patch.Property == "DefineNamedStyle" || patch.Property == "ChangeNamedStyle" ||
                patch.Property == "InsertedRowStyle" || patch.Property == "InsertedColumnStyle" ||
                (patch.Property.StartsWith("Border", StringComparison.Ordinal) &&
                    patch.Value is ExcelLineStyle lineStyle && lineStyle == ExcelLineStyle.None))
                return;
            if (pendingBounds.TryGetValue(patch.Sheet, out var bounds))
                pendingBounds[patch.Sheet] = (Math.Min(bounds.Top, patch.Top), Math.Min(bounds.Left, patch.Left),
                    Math.Max(bounds.Bottom, patch.Bottom), Math.Max(bounds.Right, patch.Right));
            else
                pendingBounds[patch.Sheet] = (patch.Top, patch.Left, patch.Bottom, patch.Right);
        }

        internal (int Top, int Left, int Bottom, int Right) GetBounds(ListoraWorksheet worksheet)
        {
            var current = worksheet.RawSheet.GetSheetActiveRange();
            if (!pendingBounds.TryGetValue(worksheet.Name, out var pending))
                return (current.StartRow, current.StartColumn, current.EndRow, current.EndColumn);
            if (current.EndRow == 0)
                return pending;
            return (Math.Min(current.StartRow, pending.Top), Math.Min(current.StartColumn, pending.Left),
                Math.Max(current.EndRow, pending.Bottom), Math.Max(current.EndColumn, pending.Right));
        }

        internal void EnsureStyleFile()
        {
            _ = RawWorkbook;
            if (рабочийПуть == null)
                throw new NotSupportedException("Для чтения и изменения оформления откройте книгу через ExcelEngine. AsListora не владеет файлом исходной книги.");
        }

        internal void FlushStyles()
        {
            if (stylePatches.Count == 0)
                return;
            EnsureStyleFile();
            string activeSheet = книга.ActiveSheet.Name;
            книга.SaveAs(рабочийПуть);
            PackageStyles.Apply(рабочийПуть, stylePatches);
            книга.Open(рабочийПуть);
            книга.SetActiveSheet(activeSheet);
            Generation++;
            stylePatches.Clear();
            pendingBounds.Clear();
        }

        internal StyleInfo ReadStyle(string sheet, int row, int column)
        {
            EnsureStyleFile();
            FlushStyles();
            книга.SaveAs(рабочийПуть);
            return PackageStyles.Read(рабочийПуть, sheet, row, column);
        }

        internal ListoraWorkbook(XmlBook книга, Func<ListoraWorkbook, bool> удалитьИзДвижка = null,
            string рабочийПуть = null, string путьСохранения = null, ListoraWorkbooks workbooks = null)
        {
            this.книга = книга ?? throw new ArgumentNullException(nameof(книга));
            this.удалитьИзДвижка = удалитьИзДвижка;
            this.рабочийПуть = рабочийПуть;
            this.путьСохранения = путьСохранения;
            this.workbooks = workbooks;
            Worksheets = new ListoraWorksheets(this);
        }


        internal XmlBook RawWorkbook
        {
            get
            {
                if (закрыта)
                    throw new ObjectDisposedException(nameof(ListoraWorkbook));
                return книга;
            }
        }

        public ListoraWorksheets Worksheets { get; }

        public ListoraWorksheet ActiveSheet => Worksheets[RawWorkbook.ActiveSheet.Name];

        public int ActiveSheetIndex
        {
            get => ActiveSheet.Index;
            set
            {
                if (value < 0 || value >= Worksheets.Count)
                    throw new ArgumentOutOfRangeException(nameof(value));
                RawWorkbook.SetActiveSheet(value);
            }
        }

        public void Activate()
        {
            _ = RawWorkbook;
            workbooks?.Activate(this);
        }

        public void Protect(string password) => RawWorkbook.Protect(password);

        public void Save()
        {
            var native = RawWorkbook;
            if (рабочийПуть == null)
                native.Save();
            else if (путьСохранения == null)
                throw new InvalidOperationException("Укажите путь или поток через SaveAs.");
            else
                SaveAs(путьСохранения);
        }

        public void SaveAs(string path)
        {
            var native = RawWorkbook;
            path = Path.GetFullPath(path);
            if (рабочийПуть == null)
            {
                native.SaveAs(path, repairUnopenedSheets: true);
                return;
            }

            if (!string.Equals(Path.GetExtension(рабочийПуть), Path.GetExtension(path),
                StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("SaveAs сохраняет книгу в её текущем формате.");

            Worksheets.SaveWorkFile(рабочийПуть);
            string временныйФайл = Path.Combine(Path.GetDirectoryName(path), Guid.NewGuid() + ".tmp");
            try
            {
                File.Copy(рабочийПуть, временныйФайл);
                File.Move(временныйФайл, path, overwrite: true);
                путьСохранения = path;
            }
            finally
            {
                if (File.Exists(временныйФайл))
                    File.Delete(временныйФайл);
            }
        }

        public void SaveAs(Stream stream)
        {
            if (stream == null)
                throw new ArgumentNullException(nameof(stream));
            _ = RawWorkbook;
            if (рабочийПуть == null)
                throw new NotSupportedException("SaveAs(Stream) доступен для книг, открытых через ExcelEngine.");

            Worksheets.SaveWorkFile(рабочийПуть);
            if (stream.CanSeek)
                stream.SetLength(stream.Position);
            using (var файл = File.OpenRead(рабочийПуть))
                файл.CopyTo(stream);
        }

        public void Close() => Dispose();

        public void Close(bool saveChanges) => Close(saveChanges, null);

        public void Close(bool saveChanges, string path)
        {
            if (saveChanges)
            {
                if (string.IsNullOrEmpty(path))
                    Save();
                else
                    SaveAs(path);
            }

            Dispose();
        }

        public void Dispose()
        {
            if (закрыта)
                return;

            закрыта = true;
            if (рабочийПуть == null)
                return;

            try { книга.Dispose(); }
            finally
            {
                удалитьИзДвижка?.Invoke(this);
                DeleteTemporaryCopy(рабочийПуть);
            }
        }

        internal static void DeleteTemporaryCopy(string path)
        {
            try
            {
                File.Delete(path);
                Directory.Delete(Path.GetDirectoryName(path));
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    public interface IWorksheets : IReadOnlyList<ListoraWorksheet>
    {
        ListoraWorksheet this[string name] { get; }
        ListoraWorksheet Create();
        ListoraWorksheet Create(string name);
        ListoraWorksheet AddCopy(int index);
        ListoraWorksheet AddCopy(IWorksheet source);
        ListoraWorksheet AddCopy(IWorksheet source, string name);
        void Remove(string name);
        void Remove(int index);
        void Remove(IWorksheet sheet);
        void RemoveAt(int index);
    }

    public sealed class ListoraWorksheets : IWorksheets
    {
        private readonly ListoraWorkbook книга;
        private readonly List<ListoraWorksheet> открытыеЛисты = new List<ListoraWorksheet>();

        internal ListoraWorksheets(ListoraWorkbook книга) => this.книга = книга;

        public int Count => книга.RawWorkbook.WorksheetsCount();
        public ListoraWorksheet this[int index] => this[книга.RawWorkbook.SheetName(index)];

        public ListoraWorksheet this[string name]
        {
            get
            {
                var native = книга.RawWorkbook;
                var лист = открытыеЛисты.Find(x => string.Equals(x.Name, name, StringComparison.OrdinalIgnoreCase));
                if (лист != null)
                    return лист;

                var исходныйЛист = native.GetByName(name);
                if (исходныйЛист == null)
                    throw new KeyNotFoundException("Лист «" + name + "» не найден.");

                лист = new ListoraWorksheet(книга, исходныйЛист);
                открытыеЛисты.Add(лист);
                return лист;
            }
        }

        public ListoraWorksheet Create(string name)
        {
            книга.FlushStyles();
            книга.RawWorkbook.CreateNewSheet(name);
            return this[Count - 1];
        }

        public ListoraWorksheet Create()
        {
            var native = книга.RawWorkbook;
            int number = 1;
            string name;
            do { name = "Sheet" + (number++).ToString(CultureInfo.InvariantCulture); }
            while (native.GetByName(name) != null);
            return Create(name);
        }

        public ListoraWorksheet AddCopy(int index) => AddCopy(this[index]);

        public ListoraWorksheet AddCopy(IWorksheet source)
        {
            if (source == null)
                throw new ArgumentNullException(nameof(source));

            var native = книга.RawWorkbook;
            string имя = source.Name;
            for (int i = 2; native.GetByName(имя) != null; i++)
            {
                string суффикс = " (" + i.ToString(CultureInfo.InvariantCulture) + ")";
                имя = source.Name.Substring(0, Math.Min(source.Name.Length, 31 - суффикс.Length)) + суффикс;
            }
            return AddCopy(source, имя);
        }

        public ListoraWorksheet AddCopy(IWorksheet source, string name)
        {
            if (!(source is ListoraWorksheet исходныйЛист))
                throw new ArgumentException("Укажите лист, открытый через адаптер.", nameof(source));

            книга.FlushStyles();
            исходныйЛист.Book.FlushStyles();
            var native = книга.RawWorkbook;
            var скопированный = ReferenceEquals(native, исходныйЛист.Book.RawWorkbook)
                ? native.CopySheet(source.Name, name)
                : native.CopySheet(исходныйЛист.Book.RawWorkbook, source.Name, name);
            return this[скопированный.Name];
        }

        public void Remove(string name)
        {
            var лист = this[name];
            книга.FlushStyles();
            книга.RawWorkbook.RemoveSheet(лист.Name);
            открытыеЛисты.Remove(лист);
        }

        public void RemoveAt(int index) => Remove(this[index].Name);
        public void Remove(int index) => RemoveAt(index);
        public void Remove(IWorksheet sheet)
        {
            if (!(sheet is ListoraWorksheet worksheet) || !ReferenceEquals(worksheet.Book, книга))
                throw new ArgumentException("Укажите лист из текущей книги.", nameof(sheet));
            Remove(worksheet.Name);
        }

        public IEnumerator<ListoraWorksheet> GetEnumerator()
        {
            for (int i = 0; i < Count; i++)
                yield return this[i];
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        internal void SaveWorkFile(string path)
        {
            книга.FlushStyles();
            книга.RawWorkbook.SaveAs(path, repairUnopenedSheets: true);
        }
    }

    public sealed partial class ListoraWorksheet : IWorksheet
    {
        private string имя;
        private XmlSheet current;
        private int generation;

        internal ListoraWorksheet(ListoraWorkbook книга, XmlSheet лист)
        {
            Book = книга;
            имя = лист.Name;
            current = лист;
            generation = книга.Generation;
            Range = new ListoraWorksheetRange(this);
            PageSetup = new ListoraPageSetup(this);
        }

        internal ListoraWorkbook Book { get; }

        internal XmlSheet RawSheet
        {
            get
            {
                _ = Book.RawWorkbook;
                if (generation != Book.Generation)
                {
                    current = Book.RawWorkbook.GetByName(имя);
                    generation = Book.Generation;
                }
                return current;
            }
        }

        public string Name
        {
            get => RawSheet.Name;
            set
            {
                Book.FlushStyles();
                Book.RawWorkbook.RenameSheet(RawSheet.Index, value);
                имя = value;
            }
        }

        public int Index => RawSheet.Index;
        public ListoraWorksheetRange Range { get; }
        public ListoraPageSetup PageSetup { get; }
        public ListoraRange this[int row, int column] => Range[row, column];
        public ListoraRange this[int firstRow, int firstColumn, int lastRow, int lastColumn] =>
            Range[firstRow, firstColumn, lastRow, lastColumn];
        public ListoraRange this[string address] => Range[address];
        public bool UsedRangeIncludesFormatting { get; set; } = true;

        public ListoraRange UsedRange => FindUsedRange() ?? Range[1, 1];
        public IRange[] Cells => FindUsedRange()?.Cells ?? Array.Empty<IRange>();
        public IRange[] Rows => FindUsedRange()?.Rows ?? Array.Empty<IRange>();
        public IRange[] Columns => FindUsedRange()?.Columns ?? Array.Empty<IRange>();

        private ListoraRange FindUsedRange()
        {
            var bounds = UsedRangeIncludesFormatting ? Book.GetBounds(this) : Range.GetDataBounds();
            return bounds.Bottom == 0 ? null : Range[bounds.Top, bounds.Left, bounds.Bottom, bounds.Right];
        }

        public void Activate()
        {
            Book.RawWorkbook.SetActiveSheet(Name);
            Book.Activate();
        }
        public void Remove() => Book.Worksheets.Remove(Name);
        public void InsertRow(int row, int count = 1) { Book.FlushStyles(); RawSheet.InsertRow(row, count); }
        public void InsertColumn(int column, int count = 1) { Book.FlushStyles(); RawSheet.InsertColumn(column, count); }

        public void InsertRow(int iRowIndex, int iRowCount, ExcelInsertOptions insertOptions) =>
            InsertFormatted(iRowIndex, iRowCount, insertOptions, true);

        public void InsertColumn(int iColumnIndex, int iColumnCount, ExcelInsertOptions insertOptions) =>
            InsertFormatted(iColumnIndex, iColumnCount, insertOptions, false);

        private void InsertFormatted(int index, int count, ExcelInsertOptions options, bool rows)
        {
            int limit = rows ? ListoraWorksheetRange.MaxRow : ListoraWorksheetRange.MaxColumn;
            if (index < 1 || index > limit)
                throw new ArgumentOutOfRangeException(nameof(index));
            if (count < 1 || count > limit - index + 1)
                throw new ArgumentOutOfRangeException(nameof(count));
            int source;
            switch (options)
            {
                case ExcelInsertOptions.FormatAsBefore: source = index - 1; break;
                // The original row/column at index moves past the entire inserted block.
                case ExcelInsertOptions.FormatAsAfter: source = index + count; break;
                case ExcelInsertOptions.FormatDefault: source = 0; break;
                default: throw new ArgumentOutOfRangeException(nameof(options));
            }
            bool copyStyle = source > 0 && source <= limit;
            if (copyStyle) Book.EnsureStyleFile();
            if (rows) InsertRow(index, count); else InsertColumn(index, count);
            if (copyStyle)
            {
                Book.Patch(new StylePatch
                {
                    Sheet = Name, Property = rows ? "InsertedRowStyle" : "InsertedColumnStyle",
                    Top = index, Bottom = index + count - 1, Value = source
                });
                Book.FlushStyles();
            }
        }
        public void DeleteRow(int row, int count = 1) { Book.FlushStyles(); RawSheet.DeleteRows(row, count); }

        public void DeleteColumn(int column, int count = 1)
        {
            if (column < 1 || column > ListoraWorksheetRange.MaxColumn)
                throw new ArgumentOutOfRangeException(nameof(column));
            if (count < 1 || count > ListoraWorksheetRange.MaxColumn - column + 1)
                throw new ArgumentOutOfRangeException(nameof(count));

            Book.FlushStyles();
            RawSheet.DeleteColumns(column, count);
        }

        public void HideRow(int row) => RawSheet.HideRow(row);
        public void HideColumn(int column) => RawSheet.HideColumn(column);
        public void SetRowHeight(int row, double height) => RawSheet.SetRowHeight(row, height);
        public void SetColumnWidth(int column, double width) => RawSheet.SetColumnWidth(column, width);
        public double GetRowHeight(int row) => RawSheet.GetRowHeight(row);
        public double GetColumnWidth(int column) => RawSheet.GetColumnWidth(column);
        public void AutofitColumn(int column) { Book.FlushStyles(); RawSheet.AutoFitColumn(column); }
        public void AutofitRow(int row)
        {
            if (row < 1 || row > ListoraWorksheetRange.MaxRow)
                throw new ArgumentOutOfRangeException(nameof(row));
            Book.FlushStyles();
            RawSheet.SetAutoHeightToRow(row);
        }
        public void AutofitColumns() { Book.FlushStyles(); RawSheet.AutofitColumns(); }
        public void FreezePanes(int row, int column) => RawSheet.FreezePanes(row, column);
        public void Protect(string password) => RawSheet.Protect(password);
        public void Unprotect(string password) => RawSheet.UnProtect(password);
    }

    public enum ExcelPageOrientation { Portrait, Landscape }

    public sealed class ListoraPageSetup
    {
        private readonly ListoraWorksheet лист;
        internal ListoraPageSetup(ListoraWorksheet лист) => this.лист = лист;

        public ExcelPageOrientation Orientation
        {
            set
            {
                if (value != ExcelPageOrientation.Portrait && value != ExcelPageOrientation.Landscape)
                    throw new ArgumentOutOfRangeException(nameof(value));
                лист.RawSheet.SetOrientation(value);
            }
        }
        public string PrintTitleRows { set => лист.RawSheet.SetRepeatRowsAddress(value); }
        public string PrintArea
        {
            set => Patch("PrintArea", string.IsNullOrEmpty(value) ? null : лист.Range[value].AddressLocal);
        }
        public int FitToPagesWide { set { CheckPages(value); Patch("FitToPagesWide", value); } }
        public int FitToPagesTall { set { CheckPages(value); Patch("FitToPagesTall", value); } }
        public double TopMargin { set => SetMargin("TopMargin", value); }
        public double BottomMargin { set => SetMargin("BottomMargin", value); }
        public double LeftMargin { set => SetMargin("LeftMargin", value); }
        public double RightMargin { set => SetMargin("RightMargin", value); }
        private void SetMargin(string property, double value)
        {
            if (value < 0 || double.IsNaN(value) || double.IsInfinity(value))
                throw new ArgumentOutOfRangeException(nameof(value));
            Patch(property, value);
        }
        private static void CheckPages(int value)
        {
            if (value < 0 || value > 32767) throw new ArgumentOutOfRangeException(nameof(value));
        }
        private void Patch(string property, object value) => лист.Book.Patch(new StylePatch
        { Sheet = лист.Name, Top = 1, Left = 1, Bottom = 1, Right = 1, Property = property, Value = value });
    }

    public sealed class ListoraWorksheetRange
    {
        private static readonly Regex АдресЯчейки = new Regex(@"^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$",
            RegexOptions.CultureInvariant);
        internal const int MaxRow = 1048576;
        internal const int MaxColumn = 16384;
        private readonly ListoraWorksheet лист;

        internal ListoraWorksheetRange(ListoraWorksheet лист) => this.лист = лист;

        public int LastRow => лист.Book.GetBounds(лист).Bottom;

        public int LastDataRow
        {
            get
            {
                var sheet = лист.RawSheet;
                var bounds = sheet.GetSheetActiveRange();
                // The active range may end in a row containing formatting only.
                for (int row = bounds.EndRow; row >= Math.Max(1, bounds.StartRow); row--)
                {
                    for (int column = Math.Max(1, bounds.StartColumn); column <= bounds.EndColumn; column++)
                    {
                        if (HasCellData(sheet, row, column))
                            return row;
                    }
                }
                return 0;
            }
        }

        internal (int Top, int Left, int Bottom, int Right) GetDataBounds()
        {
            var sheet = лист.RawSheet;
            var bounds = sheet.GetSheetActiveRange();
            int top = 0, left = MaxColumn, bottom = 0, right = 0;
            for (int row = Math.Max(1, bounds.StartRow); row <= bounds.EndRow; row++)
            {
                for (int column = Math.Max(1, bounds.StartColumn); column <= bounds.EndColumn; column++)
                {
                    if (!HasCellData(sheet, row, column))
                        continue;
                    if (top == 0)
                        top = row;
                    bottom = row;
                    left = Math.Min(left, column);
                    right = Math.Max(right, column);
                }
            }
            return bottom == 0 ? (0, 0, 0, 0) : (top, left, bottom, right);
        }

        private static bool HasCellData(XmlSheet sheet, int row, int column)
        {
            var value = sheet.GetValue(row, column);
            return (value != null && !(value is string text && text.Length == 0)) ||
                sheet.HasFormula(row, column);
        }
        public int LastColumn => лист.Book.GetBounds(лист).Right;

        public ListoraRange this[int row, int column] => this[row, column, row, column];

        public ListoraRange this[int firstRow, int firstColumn, int lastRow, int lastColumn]
        {
            get
            {
                if (firstRow < 1 || firstRow > MaxRow || lastRow < firstRow || lastRow > MaxRow)
                    throw new ArgumentOutOfRangeException(nameof(lastRow), "Строки должны быть в границах листа и идти по возрастанию.");
                if (firstColumn < 1 || firstColumn > MaxColumn || lastColumn < firstColumn || lastColumn > MaxColumn)
                    throw new ArgumentOutOfRangeException(nameof(lastColumn), "Столбцы должны быть в границах листа и идти по возрастанию.");

                return new ListoraRange(лист, firstRow, firstColumn, lastRow, lastColumn);
            }
        }

        public ListoraRange this[string address]
        {
            get
            {
                if (address == null)
                    throw new ArgumentNullException(nameof(address));

                var части = address.Trim().Split(':');
                if (части.Length > 2)
                    throw new ArgumentException("Укажите одну ячейку или непрерывный диапазон, например A1:B2.", nameof(address));

                var начало = ParseCell(части[0], address);
                var конец = части.Length == 2 ? ParseCell(части[1], address) : начало;
                return this[начало.Row, начало.Column, конец.Row, конец.Column];
            }
        }

        private static (int Row, int Column) ParseCell(string cell, string address)
        {
            var совпадение = АдресЯчейки.Match(cell);
            if (!совпадение.Success)
                throw new ArgumentException("Ожидался адрес Excel в виде A1 или $A$1.", nameof(address));

            int столбец = 0;
            foreach (char буква in совпадение.Groups[1].Value.ToUpperInvariant())
                столбец = столбец * 26 + буква - 'A' + 1;

            return (int.Parse(совпадение.Groups[2].Value, CultureInfo.InvariantCulture), столбец);
        }
    }

    public enum ExcelLineStyle
    {
        None,
        Thin,
        Medium,
        Dashed,
        Dotted,
        Thick,
        Double,
        Hair,
        Medium_dashed,
        Dash_dot,
        Medium_dash_dot,
        Dash_dot_dot,
        Medium_dash_dot_dot,
        Slanted_dash_dot
    }

    public sealed partial class ListoraRange : IRange
    {
        private readonly ListoraWorksheet worksheet;
        private XmlSheet sheet => worksheet.RawSheet;

        internal ListoraRange(ListoraWorksheet worksheet, int firstRow, int firstColumn, int lastRow, int lastColumn)
        {
            this.worksheet = worksheet;
            Row = firstRow;
            Column = firstColumn;
            LastRow = lastRow;
            LastColumn = lastColumn;
        }

        public int Row { get; }
        public int Column { get; }
        public int LastRow { get; }
        public int LastColumn { get; }
        public int Count => checked((LastRow - Row + 1) * (LastColumn - Column + 1));
        public IWorksheet Worksheet => worksheet;
        public IRange End => this[LastRow, LastColumn];
        public IRange[] Cells
        {
            get
            {
                var cells = new IRange[Count];
                int index = 0;
                ForEachCell((row, column) => cells[index++] = this[row, column]);
                return cells;
            }
        }
        public IRange[] Rows => Enumerable.Range(Row, LastRow - Row + 1)
            .Select(row => (IRange)this[row, Column, row, LastColumn]).ToArray();
        public IRange[] Columns => Enumerable.Range(Column, LastColumn - Column + 1)
            .Select(column => (IRange)this[Row, column, LastRow, column]).ToArray();
        private bool IsSingleCell => Row == LastRow && Column == LastColumn;
        public string AddressLocal => sheet.GetAddress(Row, Column, LastRow, LastColumn);
        public string Address => "'" + sheet.Name.Replace("'", "''") + "'!" + AddressLocal;
        public string AddressGlobal => sheet.GetAddressGlobal(Row, Column, LastRow, LastColumn);
        public ListoraRange this[int row, int column] => worksheet.Range[row, column];
        public ListoraRange this[int firstRow, int firstColumn, int lastRow, int lastColumn] =>
            worksheet.Range[firstRow, firstColumn, lastRow, lastColumn];
        public ListoraRange this[string address] => worksheet.Range[address];

        public IRange Offset(int rowOffset, int columnOffset) =>
            this[checked(Row + rowOffset), checked(Column + columnOffset)];

        public IRange Resize(int rowSize, int columnSize)
        {
            if (rowSize < 1 || rowSize > ListoraWorksheetRange.MaxRow - Row + 1)
                throw new ArgumentOutOfRangeException(nameof(rowSize));
            if (columnSize < 1 || columnSize > ListoraWorksheetRange.MaxColumn - Column + 1)
                throw new ArgumentOutOfRangeException(nameof(columnSize));
            return this[Row, Column, Row + rowSize - 1, Column + columnSize - 1];
        }
        public bool WrapText { get => CellStyle.WrapText; set => CellStyle.WrapText = value; }
        public ExcelHAlign HorizontalAlignment { get => CellStyle.HorizontalAlignment; set => CellStyle.HorizontalAlignment = value; }
        public ExcelVAlign VerticalAlignment { get => CellStyle.VerticalAlignment; set => CellStyle.VerticalAlignment = value; }
        public object Value2
        {
            get => ReadValue(Row, Column);
            set
            {
                if (IsSingleCell)
                    WriteValue(Row, Column, value);
                else
                    ForEachCell((row, column) => WriteValue(row, column, value));
            }
        }

        public string Value
        {
            get => IsSingleCell
                ? ToValueString(ReadValue(Row, Column))
                : ReadCommon((row, column) => ToValueString(ReadValue(row, column)));
            set => Value2 = value;
        }

        public string Text
        {
            get => IsSingleCell ? ReadText(Row, Column) : ReadCommon(ReadText);
            set
            {
                ForEachCell((row, column) =>
                {
                    string format = sheet.GetFormat(row, column);
                    SetCellValue(row, column, value);
                    if (!string.IsNullOrEmpty(value) && !string.IsNullOrEmpty(format) &&
                        !string.Equals(format, "General", StringComparison.OrdinalIgnoreCase) && format != "@")
                        sheet.UsingRange(row, column, action: range => range.SetNumberFormat("@"));
                });
            }
        }

        public string DisplayText => sheet.GetValue(Row, Column) is bool logical
            ? (logical ? "TRUE" : "FALSE")
            : sheet.GetText(Row, Column);

        public double Number
        {
            get
            {
                var value = ReadValue(Row, Column);
                if (value is DateTime date)
                    return date.ToOADate();
                return IsNumeric(value) ? Convert.ToDouble(value, CultureInfo.CurrentCulture) : double.NaN;
            }
            set
            {
                ForEachCell((row, column) =>
                {
                    bool wasText = sheet.GetFormat(row, column) == "@";
                    SetCellValue(row, column, value);
                    if (wasText)
                        sheet.UsingRange(row, column, action: range => range.SetNumberFormat("0.00"));
                });
            }
        }

        public bool Boolean
        {
            get => ReadValue(Row, Column) is bool value && value;
            set => Value2 = value;
        }

        public DateTime DateTime
        {
            get
            {
                var value = ReadValue(Row, Column);
                if (value is DateTime date)
                    return date;
                if (value is string text && !string.IsNullOrEmpty(text) && !sheet.HasFormula(Row, Column))
                    return System.DateTime.Parse(text, CultureInfo.CurrentCulture);
                return System.DateTime.MinValue;
            }
            set => Value2 = value;
        }

        public string Formula
        {
            get => ReadCommon(ReadFormula);
            set
            {
                var formula = value?.TrimStart('=');
                if (string.IsNullOrEmpty(formula))
                {
                    ClearFormulas();
                    return;
                }

                ForEachCell((row, column) => sheet.SetFormula(row, column, formula));
            }
        }

        // Stores a caller-calculated result alongside a live Excel formula.
        public void SetFormula(string formula, object calculatedValue)
        {
            if (string.IsNullOrWhiteSpace(formula) || string.IsNullOrWhiteSpace(formula.TrimStart('=')))
                throw new ArgumentException("Укажите формулу Excel.", nameof(formula));
            if (calculatedValue != null && !(calculatedValue is string) && !(calculatedValue is bool) &&
                !(calculatedValue is DateTime) && !IsNumeric(calculatedValue))
                throw new ArgumentException("Результат должен быть числом, датой, текстом или логическим значением.", nameof(calculatedValue));
            ForEachCell((row, column) => sheet.SetFormula(row, column, formula, calculatedValue));
        }

        public string NumberFormat
        {
            get => ReadCommon((row, column) => sheet.GetFormat(row, column));
            set => UseRange(range => range.SetNumberFormat(value));
        }

        public double RowHeight
        {
            get => sheet.GetRowHeight(Row);
            set
            {
                for (int row = Row; row <= LastRow; row++)
                    sheet.SetRowHeight(row, value);
            }
        }

        public double ColumnWidth
        {
            get => sheet.GetColumnWidth(Column);
            set
            {
                for (int column = Column; column <= LastColumn; column++)
                    sheet.SetColumnWidth(column, value);
            }
        }

        public ListoraRange MergeArea
        {
            get
            {
                var area = sheet.GetMergeAreaDimensions(Row, Column);
                if (!area.HasValue || area.Value.LastRow < LastRow || area.Value.LastColumn < LastColumn)
                    return null;

                return new ListoraRange(worksheet, area.Value.FirstRow, area.Value.FirstColumn,
                    area.Value.LastRow, area.Value.LastColumn);
            }
        }

        public bool IsMerged => MergeArea != null;

        public void SetValues(object[,] values)
        {
            if (values == null)
                throw new ArgumentNullException(nameof(values));
            if (values.GetLength(0) != LastRow - Row + 1 || values.GetLength(1) != LastColumn - Column + 1)
                throw new ArgumentException("Размер массива должен совпадать с размером диапазона.", nameof(values));

            ForEachCell((row, column) =>
                WriteValue(row, column, values[row - Row, column - Column]));
        }

        public void Merge()
        {
            if (IsSingleCell)
                return;

            int top = Row, left = Column, bottom = LastRow, right = LastColumn;
            var existing = sheet.GetMergeAreaDimensions(top, left);
            if (existing.HasValue && existing.Value.FirstRow == top && existing.Value.FirstColumn == left &&
                existing.Value.LastRow == bottom && existing.Value.LastColumn == right)
                return;

            // Диапазон расширяется на все пересекающиеся объединения.
            HashSet<(int Top, int Left, int Bottom, int Right)> overlaps = null;
            bool expanded;
            do
            {
                expanded = false;
                for (int row = top; row <= bottom; row++)
                {
                    for (int column = left; column <= right; column++)
                    {
                        var area = sheet.GetMergeAreaDimensions(row, column);
                        if (!area.HasValue)
                            continue;

                        var bounds = area.Value;
                        column = bounds.LastColumn;
                        overlaps ??= new HashSet<(int, int, int, int)>();
                        if (!overlaps.Add((bounds.FirstRow, bounds.FirstColumn, bounds.LastRow, bounds.LastColumn)))
                            continue;

                        expanded |= bounds.FirstRow < top || bounds.FirstColumn < left ||
                            bounds.LastRow > bottom || bounds.LastColumn > right;
                        top = Math.Min(top, bounds.FirstRow);
                        left = Math.Min(left, bounds.FirstColumn);
                        bottom = Math.Max(bottom, bounds.LastRow);
                        right = Math.Max(right, bounds.LastColumn);
                    }
                }
            } while (expanded);

            if (overlaps != null)
            {
                if (overlaps.Count == 1 && overlaps.Contains((top, left, bottom, right)))
                    return;

                foreach (var area in overlaps)
                    sheet.UnMerge(area.Top, area.Left, area.Bottom, area.Right);
            }

            sheet.UsingRange(top, left, bottom, right, range => range.Merge());
        }

        public void Merge(bool clearCells)
        {
            Merge();
            if (!clearCells)
                return;
            var area = MergeArea ?? this;
            area.ForEachCell((row, column) =>
            {
                if (row != area.Row || column != area.Column)
                    area.SetCellValue(row, column, null);
            });
        }

        public void UnMerge()
        {
            var area = MergeArea;
            if (area != null)
            {
                sheet.UnMerge(area.Row, area.Column, area.LastRow, area.LastColumn);
                return;
            }

            UseRange(range => range.UnmergeAllStartsFromCellsInRange());
        }

        public void Clear() => Clear(false);

        public void Clear(bool isClearFormat)
        {
            if (!isClearFormat)
            {
                ForEachCell((row, column) =>
                {
                    if (sheet.GetValue(row, column) != null || sheet.HasFormula(row, column))
                        SetCellValue(row, column, null);
                });
                return;
            }
            worksheet.Book.FlushStyles();
            UseRange(range => range.Clear());
        }

        public void ClearFormulas()
        {
            UseRange(range => range.ClearFormulas());
        }

        public ListoraRange CopyTo(IRange destination) => CopyTo(destination, ExcelCopyRangeOptions.All);

        public ListoraRange CopyTo(int row, int column)
        {
            int lastRow = checked(row + (LastRow - Row));
            int lastColumn = checked(column + (LastColumn - Column));
            if (row < 1 || lastRow > 1048576)
                throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1 || lastColumn > 16384)
                throw new ArgumentOutOfRangeException(nameof(column));

            worksheet.Book.FlushStyles();
            UseRange(range => range.CopyTo(row, column));
            return new ListoraRange(worksheet, row, column, lastRow, lastColumn);
        }

        public void AutofitColumns()
        {
            worksheet.Book.FlushStyles();
            UseRange(range => range.AutoFitColumns());
        }

        public void AutofitRows()
        {
            worksheet.Book.FlushStyles();
            for (int row = Row; row <= LastRow; row++)
                sheet.SetAutoHeightToRow(row);
        }

        public void Group(ExcelGroupBy groupBy, bool collapsed = false)
        {
            switch (groupBy)
            {
                case ExcelGroupBy.ByRows: sheet.Group(true, Row, LastRow, collapsed); break;
                case ExcelGroupBy.ByColumns: sheet.Group(false, Column, LastColumn, collapsed); break;
                default: throw new ArgumentOutOfRangeException(nameof(groupBy));
            }
        }

        public void BorderAround()
        {
            BorderAround(ExcelLineStyle.Thin);
        }

        public void BorderAround(ExcelLineStyle lineStyle)
        {
            if (!Enum.IsDefined(typeof(ExcelLineStyle), lineStyle))
                throw new ArgumentOutOfRangeException(nameof(lineStyle));
            PatchRectangle(Row, Column, Row, LastColumn, "BorderTop", lineStyle);
            PatchRectangle(LastRow, Column, LastRow, LastColumn, "BorderBottom", lineStyle);
            PatchRectangle(Row, Column, LastRow, Column, "BorderLeft", lineStyle);
            PatchRectangle(Row, LastColumn, LastRow, LastColumn, "BorderRight", lineStyle);
            // Apply common-edge borders while preserving other style properties.
            if (Column > 1) PatchRectangle(Row, Column - 1, LastRow, Column - 1, "BorderRight", ExcelLineStyle.None, existingCellsOnly: true);
            if (LastColumn < ListoraWorksheetRange.MaxColumn) PatchRectangle(Row, LastColumn + 1, LastRow, LastColumn + 1, "BorderLeft", ExcelLineStyle.None, existingCellsOnly: true);
            if (Row > 1) PatchRectangle(Row - 1, Column, Row - 1, LastColumn, "BorderBottom", ExcelLineStyle.None, existingCellsOnly: true);
            if (LastRow < ListoraWorksheetRange.MaxRow) PatchRectangle(LastRow + 1, Column, LastRow + 1, LastColumn, "BorderTop", ExcelLineStyle.None, existingCellsOnly: true);
        }

        public void BorderInside() => BorderInside(ExcelLineStyle.Thin);

        public void BorderInside(ExcelLineStyle lineStyle) => SetInsideBorders(lineStyle, null);

        public void BorderInside(ExcelLineStyle lineStyle, System.Drawing.Color color) =>
            SetInsideBorders(lineStyle, color);

        public void BorderInside(ExcelLineStyle lineStyle, ExcelKnownColors color) =>
            SetInsideBorders(lineStyle, CompatStyleValue.CheckColor(color));

        private void SetInsideBorders(ExcelLineStyle lineStyle, object color)
        {
            CompatStyleValue.CheckLine(lineStyle);
            if (Row < LastRow)
            {
                SetInsideEdge(Row + 1, Column, LastRow, LastColumn, "BorderTop", lineStyle, color);
                SetInsideEdge(Row, Column, LastRow - 1, LastColumn, "BorderBottom", lineStyle, color);
            }
            if (Column < LastColumn)
            {
                SetInsideEdge(Row, Column + 1, LastRow, LastColumn, "BorderLeft", lineStyle, color);
                SetInsideEdge(Row, Column, LastRow, LastColumn - 1, "BorderRight", lineStyle, color);
            }
        }

        private void SetInsideEdge(int top, int left, int bottom, int right, string edge, ExcelLineStyle lineStyle, object color)
        {
            PatchRectangle(top, left, bottom, right, edge, lineStyle);
            if (color != null && lineStyle != ExcelLineStyle.None)
                PatchRectangle(top, left, bottom, right, edge + "Color", color);
        }

        internal void Patch(string property, object value) => PatchRectangle(Row, Column, LastRow, LastColumn, property, value);
        private void PatchRectangle(int top, int left, int bottom, int right, string property, object value, bool existingCellsOnly = false)
        {
            worksheet.Book.Patch(new StylePatch { Sheet = worksheet.Name, Top = top, Left = left,
                Bottom = bottom, Right = right, Property = property, Value = value, ExistingCellsOnly = existingCellsOnly });
        }
        internal StyleInfo ReadStyle() => worksheet.Book.ReadStyle(worksheet.Name, Row, Column);

        private void UseRange(Action<XmlRange> action)
        {
            sheet.UsingRange(Row, Column, LastRow, LastColumn, action);
        }

        private void ForEachCell(Action<int, int> action)
        {
            for (int row = Row; row <= LastRow; row++)
                for (int column = Column; column <= LastColumn; column++)
                    action(row, column);
        }

        private string ReadCommon(Func<int, int, string> read)
        {
            string first = read(Row, Column);
            for (int row = Row; row <= LastRow; row++)
                for (int column = row == Row ? Column + 1 : Column; column <= LastColumn; column++)
                    if (!string.Equals(first, read(row, column), StringComparison.Ordinal))
                        return null;

            return first;
        }

        private string ReadFormula(int row, int column)
        {
            string formula = sheet.GetFormula(row, column);
            if (string.IsNullOrEmpty(formula))
                return null;
            return formula[0] == '=' ? formula : "=" + formula;
        }

        private object ReadValue(int row, int column)
        {
            var formula = ReadFormula(row, column);
            if (formula != null)
                return formula;

            var value = sheet.GetValue(row, column);
            return IsNumeric(value) ? Convert.ToDouble(value, CultureInfo.CurrentCulture) : value ?? string.Empty;
        }

        private string ReadText(int row, int column)
        {
            if (sheet.HasFormula(row, column))
                return null;

            var text = sheet.GetValue(row, column) as string;
            return string.IsNullOrEmpty(text) ? null : text;
        }

        private void WriteValue(int row, int column, object value)
        {
            var culture = CultureInfo.CurrentCulture;
            if (value is string text)
            {
                if (text.Length > 1 && text[0] == '=')
                {
                    sheet.SetFormula(row, column, text.Substring(1));
                    return;
                }

                if (sheet.GetFormat(row, column) != "@")
                {
                    if (TryParseNumber(text, culture, out double number))
                        value = number;
                    else if (bool.TryParse(text, out bool logical))
                        value = logical;
                    else if (text.EndsWith("%", StringComparison.Ordinal) &&
                        TryParseNumber(text.Substring(0, text.Length - 1), culture, out number))
                    {
                        SetCellValue(row, column, number / 100);
                        sheet.UsingRange(row, column, action: range => range.SetNumberFormat("0%"));
                        return;
                    }
                    else if (System.DateTime.TryParse(text, culture, DateTimeStyles.None, out DateTime date))
                        value = date;
                }
            }

            if (value is DateTime dateValue)
            {
                SetCellValue(row, column, dateValue);
                if (!IsDateFormat(sheet.GetFormat(row, column)))
                    sheet.UsingRange(row, column, action: range =>
                        range.SetNumberFormat(culture.DateTimeFormat.ShortDatePattern.ToLowerInvariant()));
                return;
            }

            if (IsNumeric(value))
            {
                value = sheet.GetFormat(row, column) == "@"
                    ? (object)Convert.ToString(value, culture)
                    : Convert.ToDouble(value, culture);
            }
            else if (value != null && !(value is bool) && !(value is string))
                value = Convert.ToString(value, culture);

            SetCellValue(row, column, value);
        }

        private void SetCellValue(int row, int column, object value)
        {
            if (sheet.HasFormula(row, column))
                sheet.ClearFormula(row, column);
            sheet.SetValue(row, column, value);
        }

        private static string ToValueString(object value)
        {
            if (value is bool logical)
                return logical ? "TRUE" : "FALSE";
            if (value is DateTime date && date.TimeOfDay == TimeSpan.Zero)
                return date.ToShortDateString();
            return Convert.ToString(value, CultureInfo.CurrentCulture);
        }

        private static bool IsNumeric(object value)
        {
            return value is byte || value is sbyte || value is short || value is ushort ||
                value is int || value is uint || value is long || value is ulong ||
                value is float || value is double || value is decimal;
        }

        private static bool TryParseNumber(string value, CultureInfo culture, out double number)
        {
            return double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, culture, out number) &&
                !double.IsNaN(number) && !double.IsInfinity(number);
        }

        private static bool IsDateFormat(string format)
        {
            // Quoted literals, escaped characters and color/locale annotations are not date tokens.
            string tokens = Regex.Replace(format ?? "", @"""[^""]*""|\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]",
                "", RegexOptions.IgnoreCase);
            return tokens.ToLowerInvariant().IndexOfAny(new[] { 'y', 'm', 'd', 'h', 's' }) >= 0;
        }

    }

    public enum ExcelHAlign
    {
        HAlignGeneral = 0,
        HAlignLeft = 1,
        HAlignCenter = 2,
        HAlignRight = 3,
        HAlignFill = 4,
        HAlignJustify = 5,
        HAlignCenterAcrossSelection = 6,
        HAlignDistributed = 7
    }

    public enum ExcelVAlign
    {
        VAlignTop = 0,
        VAlignCenter = 1,
        VAlignBottom = 2,
        VAlignJustify = 3,
        VAlignDistributed = 4
    }

    [Flags]
    public enum ExcelFontStyle { Regular = 0, Bold = 1, Italic = 2, Underline = 4, Strikeout = 8 }

    public enum ExcelUnderline
    {
        None = 0,
        Single = 1,
        Double = 2,
        SingleAccounting = 33,
        DoubleAccounting = 34
    }

    // Фрагмент вставляется внутрь namespace Listora.Spreadsheets в едином Listora.cs.
    // Изменения накапливаются до сохранения/структурной операции, затем применяются
    // к копиям записей OOXML. Остальные свойства исходного стиля остаются прежними.
    public sealed partial class ListoraCellStyle : IStyle
    {
        private readonly ListoraRange range;
        private readonly ListoraWorkbook namedBook;
        private ListoraFont font;

        internal ListoraCellStyle(ListoraRange range)
        {
            this.range = range ?? throw new ArgumentNullException(nameof(range));
        }

        internal ListoraCellStyle(ListoraWorkbook book, string name, bool builtIn)
        {
            namedBook = book;
            Name = name;
            BuiltIn = builtIn;
        }

        public string Name { get; }
        public bool BuiltIn { get; }
        public bool IsInitialized => true;
        internal ListoraWorkbook Owner => range?.OwnerBook ?? namedBook;
        internal ListoraRange SourceRange => range;
        public ListoraFont Font => font ??= new ListoraFont(this);

        internal StyleInfo ReadFormatting() => range != null ? range.ReadStyle() : namedBook.ReadNamedStyle(Name);

        internal void PatchFormatting(string property, object value)
        {
            if (range != null) range.Patch(property, value);
            else namedBook.ChangeNamedStyle(Name, property, value);
        }

        public bool WrapText
        {
            get => ReadFormatting().Wrap;
            set => PatchFormatting("Wrap", value);
        }

        public bool Locked
        {
            get => ReadFormatting().Locked;
            set => PatchFormatting("Locked", value);
        }

        public System.Drawing.Color Color
        {
            get => ReadFormatting().Background;
            set => PatchFormatting("Background", value);
        }

        public ExcelHAlign HorizontalAlignment
        {
            get => ReadFormatting().Horizontal;
            set
            {
                if ((uint)value > (uint)ExcelHAlign.HAlignDistributed)
                    throw new ArgumentOutOfRangeException(nameof(value));
                PatchFormatting("Horizontal", value);
            }
        }

        public ExcelVAlign VerticalAlignment
        {
            get => ReadFormatting().Vertical;
            set
            {
                if ((uint)value > (uint)ExcelVAlign.VAlignDistributed)
                    throw new ArgumentOutOfRangeException(nameof(value));
                PatchFormatting("Vertical", value);
            }
        }

        public string NumberFormat
        {
            get => range != null ? range.NumberFormat : namedBook.ReadNamedStyleFormat(Name);
            set
            {
                if (range != null) range.NumberFormat = value;
                else namedBook.ChangeNamedStyle(Name, "NumberFormat", value ?? "General");
            }
        }
    }

    public sealed partial class ListoraFont
    {
        private const ExcelFontStyle SupportedFlags =
            ExcelFontStyle.Bold | ExcelFontStyle.Italic |
            ExcelFontStyle.Underline | ExcelFontStyle.Strikeout;

        private readonly ListoraCellStyle style;

        internal ListoraFont(ListoraCellStyle style)
        {
            this.style = style;
        }

        private StyleInfo ReadFormatting() => style.ReadFormatting();
        private void PatchFormatting(string property, object value) => style.PatchFormatting(property, value);

        public bool Bold
        {
            get => ReadFormatting().Bold;
            set => PatchFormatting("Bold", value);
        }

        public bool Italic
        {
            get => ReadFormatting().Italic;
            set => PatchFormatting("Italic", value);
        }

        public bool Strikethrough
        {
            get => ReadFormatting().Strike;
            set => PatchFormatting("Strike", value);
        }

        public ExcelUnderline Underline
        {
            get => ReadFormatting().Underline;
            set
            {
                switch (value)
                {
                    case ExcelUnderline.None:
                    case ExcelUnderline.Single:
                    case ExcelUnderline.Double:
                    case ExcelUnderline.SingleAccounting:
                    case ExcelUnderline.DoubleAccounting:
                        PatchFormatting("Underline", value);
                        break;
                    default:
                        throw new ArgumentOutOfRangeException(nameof(value));
                }
            }
        }

        public double Size
        {
            get => ReadFormatting().Size;
            set
            {
                if (double.IsNaN(value) || double.IsInfinity(value) || value <= 0 || value > 409)
                    throw new ArgumentOutOfRangeException(nameof(value), "Размер шрифта должен быть больше 0 и не больше 409 пунктов.");
                PatchFormatting("Size", value);
            }
        }

        public string FontName
        {
            get => ReadFormatting().FontName;
            set
            {
                if (string.IsNullOrWhiteSpace(value))
                    throw new ArgumentException("Укажите имя шрифта.", nameof(value));
                PatchFormatting("FontName", value);
            }
        }

        public System.Drawing.Color RGBColor
        {
            get => ReadFormatting().FontColor;
            set => PatchFormatting("FontColor", value);
        }

        // Этот метод намеренно назначает весь набор выделений; отдельные свойства
        // Bold/Italic/Strikethrough/Underline изменяют только соответствующий признак.
        public void SetFlags(ExcelFontStyle flags)
        {
            if ((flags & ~SupportedFlags) != 0)
                throw new ArgumentOutOfRangeException(nameof(flags));

            PatchFormatting("Bold", (flags & ExcelFontStyle.Bold) != 0);
            PatchFormatting("Italic", (flags & ExcelFontStyle.Italic) != 0);
            PatchFormatting("Strike", (flags & ExcelFontStyle.Strikeout) != 0);
            PatchFormatting("Underline", (flags & ExcelFontStyle.Underline) != 0
                ? ExcelUnderline.Single : ExcelUnderline.None);
        }
    }

}
namespace Listora.Spreadsheets
{
    internal sealed class StylePatch
    {
        internal bool ExistingCellsOnly;
        internal string Sheet;
        internal int Top, Left, Bottom, Right;
        internal string Property;
        internal object Value;
    }

    internal sealed partial class StyleInfo
    {
        internal bool Bold { get; set; }
        internal bool Italic { get; set; }
        internal bool Strike { get; set; }
        internal bool Locked { get; set; }
        internal bool Wrap { get; set; }
        internal ExcelUnderline Underline { get; set; }
        internal double Size { get; set; }
        internal string FontName { get; set; }
        internal System.Drawing.Color FontColor { get; set; }
        internal System.Drawing.Color Background { get; set; }
        internal ExcelHAlign Horizontal { get; set; }
        internal ExcelVAlign Vertical { get; set; }
    }

    // Only standard .NET ZIP/XML APIs. Every change clones the effective original style;
    // flags, theme information and extensions not being changed remain intact.
    internal static partial class PackageStyles
    {
        private const string RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string OfficeRelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly System.Globalization.CultureInfo Invariant = System.Globalization.CultureInfo.InvariantCulture;

        internal static bool IsPagePatch(string property) =>
            property == "PrintArea" || property == "FitToPagesWide" || property == "FitToPagesTall" ||
            property == "TopMargin" || property == "BottomMargin" || property == "LeftMargin" || property == "RightMargin";

        internal static void Apply(string path, System.Collections.Generic.IReadOnlyList<StylePatch> patches)
        {
            if (patches == null) throw new System.ArgumentNullException(nameof(patches));
            if (patches.Count == 0) return;
            path = System.IO.Path.GetFullPath(path);
            string staged = path + "." + System.Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                System.IO.File.Copy(path, staged);
                using (var stream = System.IO.File.Open(staged, System.IO.FileMode.Open, System.IO.FileAccess.ReadWrite))
                using (var zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Update))
                {
                    var package = new Package(zip);
                    foreach (StylePatch patch in patches)
                    {
                        if (patch == null) throw new System.ArgumentException("Пустое изменение оформления.", nameof(patches));
                        if (package.ApplyCompatibilityPatch(patch)) continue;
                        if (patch.Property == "InsertedRowStyle" || patch.Property == "InsertedColumnStyle")
                        {
                            package.GetSheet(patch.Sheet).CopyInsertedStyle(patch.Top, patch.Bottom,
                                (int)patch.Value, patch.Property == "InsertedRowStyle");
                            continue;
                        }
                        if (IsPagePatch(patch.Property))
                        {
                            package.PagePatch(patch);
                            continue;
                        }
                        ValidatePosition(patch.Top, patch.Left);
                        ValidatePosition(patch.Bottom, patch.Right);
                        if (patch.Bottom < patch.Top || patch.Right < patch.Left)
                            throw new System.ArgumentException("Некорректные границы диапазона.");
                        Sheet sheet = package.GetSheet(patch.Sheet);
                        var changed = new System.Collections.Generic.Dictionary<int, int>();
                        for (int row = patch.Top; row <= patch.Bottom; row++)
                            for (int col = patch.Left; col <= patch.Right; col++)
                            {
                                if (patch.ExistingCellsOnly && !sheet.HasCell(row, col))
                                    continue;
                                int original = sheet.StyleAt(row, col);
                                int replacement;
                                if (!changed.TryGetValue(original, out replacement))
                                {
                                    replacement = package.Styles.Change(original, patch.Property, patch.Value);
                                    changed.Add(original, replacement);
                                }
                                if (replacement != original)
                                    sheet.Cell(row, col).SetAttributeValue("s", replacement);
                            }
                    }
                    package.Save();
                }
                System.IO.File.Move(staged, path, true);
            }
            finally
            {
                if (System.IO.File.Exists(staged)) System.IO.File.Delete(staged);
            }
        }

        internal static StyleInfo Read(string path, string sheet, int row, int col)
        {
            ValidatePosition(row, col);
            using (var stream = System.IO.File.OpenRead(path))
            using (var zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read))
            {
                var package = new Package(zip);
                return package.Styles.Read(package.GetSheet(sheet).StyleAt(row, col));
            }
        }

        private static void ValidatePosition(int row, int col)
        {
            if (row < 1 || row > 1048576 || col < 1 || col > 16384)
                throw new System.ArgumentOutOfRangeException("Координаты вне допустимой области Excel.");
        }
        private static int Int(System.Xml.Linq.XAttribute attribute, int fallback = 0)
        {
            int value;
            return attribute != null && int.TryParse(attribute.Value, out value) ? value : fallback;
        }
        private static bool Bool(string value, bool fallback = false)
        {
            return value == null ? fallback : value == "1" || string.Equals(value, "true", System.StringComparison.OrdinalIgnoreCase);
        }
        private static System.Xml.Linq.XDocument Load(System.IO.Compression.ZipArchive zip, string path)
        {
            var entry = zip.GetEntry(path);
            if (entry == null) return null;
            using (var stream = entry.Open())
            using (var reader = System.Xml.XmlReader.Create(stream, new System.Xml.XmlReaderSettings
            { DtdProcessing = System.Xml.DtdProcessing.Prohibit, XmlResolver = null }))
                return System.Xml.Linq.XDocument.Load(reader, System.Xml.Linq.LoadOptions.PreserveWhitespace);
        }
        private static void Write(System.IO.Compression.ZipArchive zip, string path, System.Xml.Linq.XDocument document)
        {
            var old = zip.Mode == ZipArchiveMode.Update ? zip.GetEntry(path) : null;
            if (old != null) old.Delete();
            var entry = zip.CreateEntry(path, System.IO.Compression.CompressionLevel.Optimal);
            using (var stream = entry.Open())
            using (var writer = System.Xml.XmlWriter.Create(stream, new System.Xml.XmlWriterSettings
            { Encoding = new System.Text.UTF8Encoding(false), Indent = false, CloseOutput = false }))
                document.Save(writer);
        }
        private static string ResolvePart(string origin, string target)
        {
            return System.Uri.UnescapeDataString(new System.Uri(new System.Uri("http://package/" + origin), target).AbsolutePath.TrimStart('/'));
        }

        internal sealed partial class Package
        {
            private readonly System.IO.Compression.ZipArchive zip;
            private readonly System.Xml.Linq.XDocument workbook, relationships;
            private readonly string workbookPath, relationsPath, stylesPath;
            private bool addedStyles;
            private bool changedWorkbook;
            private readonly System.Collections.Generic.Dictionary<string, Sheet> sheets =
                new System.Collections.Generic.Dictionary<string, Sheet>(System.StringComparer.OrdinalIgnoreCase);
            internal readonly StyleTable Styles;

            internal Package(System.IO.Compression.ZipArchive zip)
            {
                this.zip = zip;
                workbookPath = "xl/workbook.xml";
                var rootRels = Load(zip, "_rels/.rels");
                if (rootRels != null)
                    foreach (var rel in rootRels.Root.Elements())
                        if (((string)rel.Attribute("Type") ?? "").EndsWith("/officeDocument", System.StringComparison.Ordinal))
                            workbookPath = ResolvePart("", (string)rel.Attribute("Target"));
                workbook = Load(zip, workbookPath) ?? throw new System.IO.InvalidDataException("Не найдена книга XLSX.");
                string directory = workbookPath.Substring(0, workbookPath.LastIndexOf('/') + 1);
                relationsPath = directory + "_rels/" + workbookPath.Substring(directory.Length) + ".rels";
                relationships = Load(zip, relationsPath) ?? new System.Xml.Linq.XDocument(new System.Xml.Linq.XElement(System.Xml.Linq.XName.Get("Relationships", RelNs)));
                string themePath = null;
                foreach (var rel in relationships.Root.Elements())
                {
                    string type = (string)rel.Attribute("Type") ?? "";
                    if (type.EndsWith("/styles", System.StringComparison.Ordinal)) stylesPath = ResolvePart(workbookPath, (string)rel.Attribute("Target"));
                    if (type.EndsWith("/theme", System.StringComparison.Ordinal)) themePath = ResolvePart(workbookPath, (string)rel.Attribute("Target"));
                }
                if (stylesPath == null)
                {
                    stylesPath = directory + "styles.xml";
                    string id = "rIdListoraStyles";
                    int suffix = 0;
                    while (FindRel(id) != null) id = "rIdListoraStyles" + (++suffix).ToString(Invariant);
                    relationships.Root.Add(new System.Xml.Linq.XElement(System.Xml.Linq.XName.Get("Relationship", RelNs),
                        new System.Xml.Linq.XAttribute("Id", id), new System.Xml.Linq.XAttribute("Type", OfficeRelNs + "/styles"),
                        new System.Xml.Linq.XAttribute("Target", "styles.xml")));
                    addedStyles = true;
                }
                Styles = new StyleTable(Load(zip, stylesPath), themePath == null ? null : Load(zip, themePath));
            }

            private System.Xml.Linq.XElement FindRel(string id)
            {
                foreach (var rel in relationships.Root.Elements())
                    if ((string)rel.Attribute("Id") == id) return rel;
                return null;
            }

            internal Sheet GetSheet(string name)
            {
                if (name == null) throw new System.ArgumentNullException(nameof(name));
                Sheet result;
                if (sheets.TryGetValue(name, out result)) return result;
                var ns = workbook.Root.Name.Namespace;
                foreach (var sheet in workbook.Root.Element(ns + "sheets").Elements(ns + "sheet"))
                {
                    if (!string.Equals((string)sheet.Attribute("name"), name, System.StringComparison.OrdinalIgnoreCase)) continue;
                    string id = null;
                    foreach (var attr in sheet.Attributes()) if (attr.Name.LocalName == "id") id = attr.Value;
                    var rel = FindRel(id);
                    if (rel == null || (string)rel.Attribute("TargetMode") == "External")
                        throw new System.IO.InvalidDataException("Не найдена связь листа: " + name);
                    string path = ResolvePart(workbookPath, (string)rel.Attribute("Target"));
                    result = new Sheet(path, Load(zip, path) ?? throw new System.IO.InvalidDataException("Не найден XML листа: " + name));
                    result.Attach(this, (string)sheet.Attribute("name"));
                    sheets.Add(name, result);
                    return result;
                }
                throw new System.ArgumentException("Не найден лист: " + name, nameof(name));
            }
            internal void PagePatch(StylePatch patch)
            {
                Sheet target = GetSheet(patch.Sheet);
                if (patch.Property.EndsWith("Margin", StringComparison.Ordinal))
                {
                    target.SetMargin(patch.Property, (double)patch.Value);
                    return;
                }
                if (patch.Property != "PrintArea") { target.Fit(patch.Property, System.Convert.ToInt32(patch.Value, Invariant)); return; }
                var ns = workbook.Root.Name.Namespace;
                int index = 0;
                foreach (var sheet in workbook.Root.Element(ns + "sheets").Elements(ns + "sheet"))
                {
                    if (string.Equals((string)sheet.Attribute("name"), patch.Sheet, System.StringComparison.OrdinalIgnoreCase)) break;
                    index++;
                }
                var names = workbook.Root.Element(ns + "definedNames");
                if (names == null)
                {
                    names = new System.Xml.Linq.XElement(ns + "definedNames");
                    System.Xml.Linq.XElement before = null;
                    foreach (var item in workbook.Root.Elements())
                        if (System.Array.IndexOf(new[] { "calcPr","oleSize","customWorkbookViews","pivotCaches","smartTagPr","smartTagTypes","webPublishing","fileRecoveryPr","webPublishObjects","extLst" }, item.Name.LocalName) >= 0) { before = item; break; }
                    if (before == null) workbook.Root.Add(names); else before.AddBeforeSelf(names);
                }
                var remove = new System.Collections.Generic.List<System.Xml.Linq.XElement>();
                foreach (var name in names.Elements(ns + "definedName"))
                    if ((string)name.Attribute("name") == "_xlnm.Print_Area" && Int(name.Attribute("localSheetId"), -1) == index) remove.Add(name);
                foreach (var name in remove) name.Remove();
                string area = (string)patch.Value;
                if (!string.IsNullOrWhiteSpace(area))
                {
                    if (area.StartsWith("=", System.StringComparison.Ordinal)) area = area.Substring(1);
                    if (area.IndexOf('!') < 0)
                        area = QuoteSheet(patch.Sheet) + "!" +
                            Regex.Replace(area, @"\$?([A-Za-z]+)\$?([0-9]+)", m => "$" + m.Groups[1].Value + "$" + m.Groups[2].Value);
                    names.Add(new System.Xml.Linq.XElement(ns + "definedName", new System.Xml.Linq.XAttribute("name", "_xlnm.Print_Area"),
                        new System.Xml.Linq.XAttribute("localSheetId", index), area));
                }
                if (!names.HasElements) names.Remove();
                changedWorkbook = true;
            }
            internal void Save(ZipArchive target = null, bool repairUnopenedSheets = false)
            {
                var zip = target ?? this.zip;
                Write(zip, stylesPath, Styles.Document);
                foreach (Sheet sheet in sheets.Values)
                {
                    if (target != null) sheet.UpdateDimension();
                    RepairSheetViews(sheet.Document);
                    Write(zip, sheet.Path, sheet.Document);
                }
                if (repairUnopenedSheets)
                    RepairUnopenedSheetViews(zip);
                if (changedWorkbook) Write(zip, workbookPath, workbook);
                if (addedStyles)
                {
                    Write(zip, relationsPath, relationships);
                    var types = Load(zip, "[Content_Types].xml") ?? throw new System.IO.InvalidDataException("Нет [Content_Types].xml.");
                    var ns = types.Root.Name.Namespace;
                    types.Root.Add(new System.Xml.Linq.XElement(ns + "Override", new System.Xml.Linq.XAttribute("PartName", "/" + stylesPath),
                        new System.Xml.Linq.XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml")));
                    Write(zip, "[Content_Types].xml", types);
                }
            }
        }

        internal sealed partial class Sheet
        {
            internal readonly string Path;
            internal readonly System.Xml.Linq.XDocument Document;
            private readonly System.Xml.Linq.XNamespace ns;
            private readonly System.Xml.Linq.XElement data;
            private readonly System.Collections.Generic.SortedDictionary<int, System.Xml.Linq.XElement> rows =
                new System.Collections.Generic.SortedDictionary<int, System.Xml.Linq.XElement>();
            private readonly System.Collections.Generic.Dictionary<int, System.Collections.Generic.SortedDictionary<int, System.Xml.Linq.XElement>> cells =
                new System.Collections.Generic.Dictionary<int, System.Collections.Generic.SortedDictionary<int, System.Xml.Linq.XElement>>();
            private readonly System.Collections.Generic.List<System.Xml.Linq.XElement> columns = new System.Collections.Generic.List<System.Xml.Linq.XElement>();

            internal Sheet(string path, System.Xml.Linq.XDocument document)
            {
                Path = path; Document = document; ns = document.Root.Name.Namespace;
                data = document.Root.Element(ns + "sheetData");
                if (data == null) throw new System.IO.InvalidDataException("Лист не содержит sheetData.");
                foreach (var row in data.Elements(ns + "row"))
                {
                    int r = Int(row.Attribute("r"));
                    rows[r] = row;
                    var rowCells = new System.Collections.Generic.SortedDictionary<int, System.Xml.Linq.XElement>();
                    foreach (var cell in row.Elements(ns + "c")) rowCells[Column((string)cell.Attribute("r"))] = cell;
                    cells[r] = rowCells;
                }
                var cols = document.Root.Element(ns + "cols");
                if (cols != null) columns.AddRange(cols.Elements(ns + "col"));
            }
            internal bool HasCell(int row, int col) => cells.TryGetValue(row, out var rowCells) && rowCells.ContainsKey(col);

            internal int StyleAt(int row, int col)
            {
                System.Collections.Generic.SortedDictionary<int, System.Xml.Linq.XElement> rowCells;
                System.Xml.Linq.XElement cell, r;
                if (cells.TryGetValue(row, out rowCells) && rowCells.TryGetValue(col, out cell) && cell.Attribute("s") != null)
                    return Int(cell.Attribute("s"));
                if (rows.TryGetValue(row, out r) && r.Attribute("s") != null) return Int(r.Attribute("s"));
                foreach (var column in columns)
                    if (col >= Int(column.Attribute("min")) && col <= Int(column.Attribute("max"))) return Int(column.Attribute("style"));
                return 0;
            }
            internal void CopyInsertedStyle(int first, int last, int source, bool byRow)
            {
                if (byRow)
                {
                    rows.TryGetValue(source, out var sourceRow);
                    cells.TryGetValue(source, out var sourceCells);
                    for (int row = first; row <= last; row++)
                    {
                        rows.TryGetValue(row, out var targetRow);
                        if (targetRow != null || sourceRow?.Attribute("ht") != null ||
                            sourceRow?.Attribute("s") != null || sourceRow?.Attribute("hidden") != null)
                        {
                            targetRow = targetRow ?? GetOrCreateRow(row);
                            foreach (var name in new[] { "s", "customFormat", "ht", "customHeight", "hidden" })
                                targetRow.SetAttributeValue(name, (string)sourceRow?.Attribute(name));
                        }
                        cells.TryGetValue(row, out var targetCells);
                        var relevant = new HashSet<int>();
                        if (sourceCells != null) relevant.UnionWith(sourceCells.Keys);
                        if (targetCells != null) relevant.UnionWith(targetCells.Keys);
                        foreach (int col in relevant.OrderBy(x => x))
                            SetStyleIfDifferent(row, col, StyleAt(source, col));
                    }
                    return;
                }

                var sourceColumn = columns.FirstOrDefault(c => Int(c.Attribute("min")) <= source && Int(c.Attribute("max")) >= source);
                var definition = new System.Xml.Linq.XElement(ns + "col",
                    new System.Xml.Linq.XAttribute("min", first), new System.Xml.Linq.XAttribute("max", last));
                foreach (var name in new[] { "style", "width", "customWidth", "bestFit", "hidden" })
                    definition.SetAttributeValue(name, (string)sourceColumn?.Attribute(name));
                var cols = Document.Root.Element(ns + "cols");
                if (cols != null || definition.Attributes().Count() > 2)
                {
                    if (cols == null)
                    {
                        cols = new System.Xml.Linq.XElement(ns + "cols");
                        data.AddBeforeSelf(cols);
                    }
                    foreach (var col in columns.ToArray())
                    {
                        int min = Int(col.Attribute("min")), max = Int(col.Attribute("max"));
                        if (max < first || min > last) continue;
                        if (min < first)
                        {
                            var left = new System.Xml.Linq.XElement(col);
                            left.SetAttributeValue("max", first - 1);
                            col.AddBeforeSelf(left);
                        }
                        if (max > last)
                        {
                            var right = new System.Xml.Linq.XElement(col);
                            right.SetAttributeValue("min", last + 1);
                            col.AddBeforeSelf(right);
                        }
                        col.Remove();
                    }
                    if (definition.Attributes().Count() > 2)
                    {
                        var next = cols.Elements(ns + "col").FirstOrDefault(c => Int(c.Attribute("min")) > first);
                        if (next == null) cols.Add(definition); else next.AddBeforeSelf(definition);
                    }
                    columns.Clear();
                    columns.AddRange(cols.Elements(ns + "col"));
                    if (!cols.HasElements) cols.Remove();
                }
                foreach (int row in rows.Keys)
                {
                    int style = StyleAt(row, source);
                    for (int col = first; col <= last; col++)
                        SetStyleIfDifferent(row, col, style);
                }
            }

            private void SetStyleIfDifferent(int row, int col, int style)
            {
                if (StyleAt(row, col) != style)
                    Cell(row, col).SetAttributeValue("s", style);
            }

            private System.Xml.Linq.XElement GetOrCreateRow(int row)
            {
                System.Xml.Linq.XElement r;
                if (!rows.TryGetValue(row, out r))
                {
                    r = new System.Xml.Linq.XElement(ns + "row", new System.Xml.Linq.XAttribute("r", row));
                    System.Xml.Linq.XElement next = null;
                    foreach (var item in rows) if (item.Key > row) { next = item.Value; break; }
                    if (next == null) data.Add(r); else next.AddBeforeSelf(r);
                    rows.Add(row, r);
                    cells.Add(row, new System.Collections.Generic.SortedDictionary<int, System.Xml.Linq.XElement>());
                }
                return r;
            }

            internal System.Xml.Linq.XElement Cell(int row, int col)
            {
                var r = GetOrCreateRow(row);
                var rowCells = cells[row];
                System.Xml.Linq.XElement cell;
                if (!rowCells.TryGetValue(col, out cell))
                {
                    cell = new System.Xml.Linq.XElement(ns + "c", new System.Xml.Linq.XAttribute("r", Address(row, col)));
                    System.Xml.Linq.XElement next = null;
                    foreach (var item in rowCells) if (item.Key > col) { next = item.Value; break; }
                    if (next != null) next.AddBeforeSelf(cell);
                    else
                    {
                        var ext = r.Element(ns + "extLst");
                        if (ext == null) r.Add(cell); else ext.AddBeforeSelf(cell);
                    }
                    rowCells.Add(col, cell);
                }
                return cell;
            }
            internal void Fit(string property, int pages)
            {
                if (pages < 0 || pages > 32767) throw new System.ArgumentOutOfRangeException(nameof(pages));
                var setup = Document.Root.Element(ns + "pageSetup");
                if (setup == null)
                {
                    setup = new System.Xml.Linq.XElement(ns + "pageSetup");
                    AddBeforeLater(setup, new[] { "headerFooter","rowBreaks","colBreaks","customProperties","cellWatches","ignoredErrors","smartTags","drawing","legacyDrawing","legacyDrawingHF","picture","oleObjects","controls","webPublishItems","tableParts","extLst" });
                }
                setup.SetAttributeValue(property == "FitToPagesWide" ? "fitToWidth" : "fitToHeight", pages);
                var sheetPr = Document.Root.Element(ns + "sheetPr");
                if (sheetPr == null) { sheetPr = new System.Xml.Linq.XElement(ns + "sheetPr"); Document.Root.AddFirst(sheetPr); }
                var fit = sheetPr.Element(ns + "pageSetUpPr");
                if (fit == null) { fit = new System.Xml.Linq.XElement(ns + "pageSetUpPr"); sheetPr.Add(fit); }
                fit.SetAttributeValue("fitToPage", "1");
            }

            internal void SetMargin(string property, double value)
            {
                var margins = Document.Root.Element(ns + "pageMargins");
                if (margins == null)
                {
                    margins = new System.Xml.Linq.XElement(ns + "pageMargins",
                        new System.Xml.Linq.XAttribute("left", 0.7), new System.Xml.Linq.XAttribute("right", 0.7),
                        new System.Xml.Linq.XAttribute("top", 0.75), new System.Xml.Linq.XAttribute("bottom", 0.75),
                        new System.Xml.Linq.XAttribute("header", 0.3), new System.Xml.Linq.XAttribute("footer", 0.3));
                    AddBeforeLater(margins, new[] { "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties",
                        "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
                        "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst" });
                }
                string side = property.Substring(0, property.Length - "Margin".Length).ToLowerInvariant();
                margins.SetAttributeValue(side, value);
            }
            private void AddBeforeLater(System.Xml.Linq.XElement element, string[] later)
            {
                foreach (var child in Document.Root.Elements())
                    if (System.Array.IndexOf(later, child.Name.LocalName) >= 0) { child.AddBeforeSelf(element); return; }
                Document.Root.Add(element);
            }
            private static int Column(string address)
            {
                int result = 0;
                foreach (char c in address ?? "")
                {
                    if (c < 'A' || c > 'Z') break;
                    result = result * 26 + c - 'A' + 1;
                }
                return result;
            }
            private static string Address(int row, int col)
            {
                string letters = "";
                while (col > 0) { col--; letters = (char)('A' + col % 26) + letters; col /= 26; }
                return letters + row.ToString(Invariant);
            }
        }

        internal sealed partial class StyleTable
        {
            internal readonly System.Xml.Linq.XDocument Document;
            private readonly System.Xml.Linq.XNamespace ns;
            private readonly System.Xml.Linq.XElement fonts, fills, borders, xfs, styleXfs;
            private readonly System.Collections.Generic.List<System.Xml.Linq.XElement> fontList, fillList, borderList, xfList, styleXfList;
            private readonly System.Collections.Generic.Dictionary<string, int> fontIds, fillIds, borderIds, xfIds;
            private readonly System.Xml.Linq.XDocument theme;
            private readonly System.Collections.Generic.Dictionary<string, int> transitions =
                new System.Collections.Generic.Dictionary<string, int>(System.StringComparer.Ordinal);

            internal StyleTable(System.Xml.Linq.XDocument document, System.Xml.Linq.XDocument theme)
            {
                this.theme = theme;
                Document = document ?? System.Xml.Linq.XDocument.Parse(
                    "<styleSheet xmlns=\"" + MainNs + "\"><fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/></font></fonts>" +
                    "<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>" +
                    "<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>" +
                    "<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>" +
                    "<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>" +
                    "<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles></styleSheet>");
                ns = Document.Root.Name.Namespace;
                fonts = Required("fonts"); fills = Required("fills"); borders = Required("borders");
                xfs = Required("cellXfs"); styleXfs = Document.Root.Element(ns + "cellStyleXfs");
                fontList = List(fonts); fillList = List(fills); borderList = List(borders); xfList = List(xfs);
                styleXfList = styleXfs == null ? new System.Collections.Generic.List<System.Xml.Linq.XElement>() : List(styleXfs);
                fontIds = Index(fontList); fillIds = Index(fillList); borderIds = Index(borderList); xfIds = Index(xfList);
            }
            private System.Xml.Linq.XElement Required(string name)
            {
                return Document.Root.Element(ns + name) ?? throw new System.IO.InvalidDataException("В styles.xml нет " + name);
            }
            private static System.Collections.Generic.List<System.Xml.Linq.XElement> List(System.Xml.Linq.XElement parent)
            { return new System.Collections.Generic.List<System.Xml.Linq.XElement>(parent.Elements()); }
            private static string Key(System.Xml.Linq.XElement item)
            { return item.ToString(System.Xml.Linq.SaveOptions.DisableFormatting); }
            private static System.Collections.Generic.Dictionary<string, int> Index(System.Collections.Generic.List<System.Xml.Linq.XElement> items)
            {
                var result = new System.Collections.Generic.Dictionary<string, int>(System.StringComparer.Ordinal);
                for (int i = 0; i < items.Count; i++) if (!result.ContainsKey(Key(items[i]))) result.Add(Key(items[i]), i);
                return result;
            }
            private static int Add(System.Xml.Linq.XElement parent, System.Collections.Generic.List<System.Xml.Linq.XElement> items,
                System.Collections.Generic.Dictionary<string, int> ids, System.Xml.Linq.XElement item)
            {
                string key = Key(item); int id;
                if (ids.TryGetValue(key, out id)) return id;
                id = items.Count; parent.Add(item); items.Add(item); ids.Add(key, id);
                parent.SetAttributeValue("count", items.Count);
                return id;
            }
            private System.Xml.Linq.XElement Xf(int id)
            {
                if (id < 0 || id >= xfList.Count) throw new System.IO.InvalidDataException("Неверный индекс стиля ячейки: " + id);
                return xfList[id];
            }
            private System.Xml.Linq.XElement Base(System.Xml.Linq.XElement xf)
            {
                int id = Int(xf.Attribute("xfId"));
                return id >= 0 && id < styleXfList.Count ? styleXfList[id] : null;
            }
            private int EffectiveId(System.Xml.Linq.XElement xf, string name)
            { return Int(xf.Attribute(name) ?? Base(xf)?.Attribute(name)); }
            private System.Xml.Linq.XElement Part(System.Xml.Linq.XElement xf, string name)
            { return xf.Element(ns + name) ?? Base(xf)?.Element(ns + name); }
            private System.Xml.Linq.XElement Item(System.Collections.Generic.List<System.Xml.Linq.XElement> items, int id)
            {
                if (id < 0 || id >= items.Count) throw new System.IO.InvalidDataException("Некорректный индекс компонента стиля.");
                return items[id];
            }
            private void SetChild(System.Xml.Linq.XElement parent, string name, System.Xml.Linq.XElement replacement)
            {
                var old = parent.Element(ns + name);
                if (old != null) { old.ReplaceWith(replacement); return; }
                // xf order: alignment, protection, extLst.
                System.Xml.Linq.XElement before = null;
                if (name == "alignment") before = parent.Element(ns + "protection") ?? parent.Element(ns + "extLst");
                if (name == "protection") before = parent.Element(ns + "extLst");
                if (before == null) parent.Add(replacement); else before.AddBeforeSelf(replacement);
            }

            internal int Change(int id, string property, object value)
            {
                string transition = id.ToString(Invariant) + "|" + property + "|" +
                    (value is System.Drawing.Color ? Argb(value) : System.Convert.ToString(value, Invariant));
                int known;
                if (transitions.TryGetValue(transition, out known)) return known;
                var original = Xf(id);
                var xf = new System.Xml.Linq.XElement(original);
                switch (property)
                {
                    case "Bold": case "Italic": case "Strike": case "Underline": case "Size": case "FontName": case "FontColor":
                        var font = new System.Xml.Linq.XElement(Item(fontList, EffectiveId(original, "fontId")));
                        string child = property == "Bold" ? "b" : property == "Italic" ? "i" : property == "Strike" ? "strike" :
                            property == "Underline" ? "u" : property == "Size" ? "sz" : property == "FontName" ? "name" : "color";
                        var old = font.Element(ns + child);
                        System.Xml.Linq.XElement part = null;
                        if (property == "Bold" || property == "Italic" || property == "Strike")
                        { if ((bool)value) part = new System.Xml.Linq.XElement(ns + child); }
                        else if (property == "Underline")
                        {
                            string underline = UnderlineName((ExcelUnderline)value);
                            if (underline != null) part = new System.Xml.Linq.XElement(ns + child, new System.Xml.Linq.XAttribute("val", underline));
                        }
                        else if (property == "Size")
                        {
                            double size = System.Convert.ToDouble(value, Invariant);
                            if (double.IsNaN(size) || double.IsInfinity(size) || size <= 0 || size > 409)
                                throw new System.ArgumentOutOfRangeException(nameof(value), "Размер шрифта должен быть от 0 до 409.");
                            part = new System.Xml.Linq.XElement(ns + child, new System.Xml.Linq.XAttribute("val", size.ToString("R", Invariant)));
                        }
                        else if (property == "FontName")
                        {
                            string name = (string)value;
                            if (string.IsNullOrWhiteSpace(name)) throw new System.ArgumentException("Укажите имя шрифта.");
                            part = new System.Xml.Linq.XElement(ns + child, new System.Xml.Linq.XAttribute("val", name));
                            // Explicit font name takes precedence over major/minor theme font schemes.
                            font.Element(ns + "scheme")?.Remove();
                        }
                        else part = new System.Xml.Linq.XElement(ns + child,
                            ((System.Drawing.Color)value).IsEmpty
                                ? new System.Xml.Linq.XAttribute("auto", "1")
                                : new System.Xml.Linq.XAttribute("rgb", Argb(value)));
                        if (old != null) { if (part == null) old.Remove(); else old.ReplaceWith(part); }
                        else if (part != null) InsertFontProperty(font, part);
                        xf.SetAttributeValue("fontId", Add(fonts, fontList, fontIds, font)); xf.SetAttributeValue("applyFont", "1");
                        break;
                    case "Background":
                        var fill = new System.Xml.Linq.XElement(Item(fillList, EffectiveId(original, "fillId")));
                        fill.RemoveNodes();
                        var color = (System.Drawing.Color)value;
                        fill.Add(color.IsEmpty ? new System.Xml.Linq.XElement(ns + "patternFill", new System.Xml.Linq.XAttribute("patternType", "none")) :
                            new System.Xml.Linq.XElement(ns + "patternFill", new System.Xml.Linq.XAttribute("patternType", "solid"),
                            new System.Xml.Linq.XElement(ns + "fgColor", new System.Xml.Linq.XAttribute("rgb", Argb(value))),
                            new System.Xml.Linq.XElement(ns + "bgColor", new System.Xml.Linq.XAttribute("indexed", 64))));
                        xf.SetAttributeValue("fillId", Add(fills, fillList, fillIds, fill)); xf.SetAttributeValue("applyFill", "1");
                        break;
                    case "Locked":
                        var protection = new System.Xml.Linq.XElement(Part(original, "protection") ?? new System.Xml.Linq.XElement(ns + "protection"));
                        protection.SetAttributeValue("locked", (bool)value ? "1" : "0");
                        SetChild(xf, "protection", protection); xf.SetAttributeValue("applyProtection", "1");
                        break;
                    case "Wrap": case "Horizontal": case "Vertical":
                        var alignment = new System.Xml.Linq.XElement(Part(original, "alignment") ?? new System.Xml.Linq.XElement(ns + "alignment"));
                        alignment.SetAttributeValue(property == "Wrap" ? "wrapText" : property == "Horizontal" ? "horizontal" : "vertical",
                            property == "Wrap" ? ((bool)value ? "1" : "0") : property == "Horizontal" ? HorizontalName((ExcelHAlign)value) : VerticalName((ExcelVAlign)value));
                        SetChild(xf, "alignment", alignment); xf.SetAttributeValue("applyAlignment", "1");
                        break;
                    default:
                        if (!TryChangeCompat(xf, original, property, value))
                            throw new System.ArgumentException("Неизвестное свойство оформления: " + property, nameof(property));
                        break;
                }
                int result = Add(xfs, xfList, xfIds, xf);
                transitions.Add(transition, result);
                return result;
            }

            internal StyleInfo Read(int id)
            {
                var xf = Xf(id);
                var font = Item(fontList, EffectiveId(xf, "fontId"));
                var fill = Item(fillList, EffectiveId(xf, "fillId"));
                var alignment = Part(xf, "alignment");
                var protection = Part(xf, "protection");
                double size;
                if (!double.TryParse((string)font.Element(ns + "sz")?.Attribute("val"), System.Globalization.NumberStyles.Float, Invariant, out size)) size = 11;
                string underline = (string)font.Element(ns + "u")?.Attribute("val");
                var pattern = fill.Element(ns + "patternFill");
                return FillCompatStyle(new StyleInfo
                {
                    Bold = Flag(font, "b"), Italic = Flag(font, "i"), Strike = Flag(font, "strike"),
                    Underline = font.Element(ns + "u") == null ? ExcelUnderline.None : UnderlineValue(underline),
                    Size = size, FontName = (string)font.Element(ns + "name")?.Attribute("val") ?? "Calibri",
                    FontColor = ReadColor(font.Element(ns + "color"), System.Drawing.Color.Black),
                    Background = pattern == null || (string)pattern.Attribute("patternType") == "none" ? System.Drawing.Color.Empty :
                        ReadColor(pattern.Element(ns + "fgColor"), System.Drawing.Color.Empty),
                    Locked = Bool((string)protection?.Attribute("locked"), true), Wrap = Bool((string)alignment?.Attribute("wrapText")),
                    Horizontal = HorizontalValue((string)alignment?.Attribute("horizontal")),
                    Vertical = VerticalValue((string)alignment?.Attribute("vertical"))
                }, font, pattern, xf);
            }
            private bool Flag(System.Xml.Linq.XElement font, string name)
            { var flag = font.Element(ns + name); return flag != null && Bool((string)flag.Attribute("val"), true); }
            private System.Drawing.Color ReadColor(System.Xml.Linq.XElement color, System.Drawing.Color fallback)
            {
                if (color == null) return fallback;
                string rgb = (string)color.Attribute("rgb");
                if (rgb == null && color.Attribute("theme") != null && theme != null)
                {
                    System.Xml.Linq.XElement scheme = null;
                    foreach (var element in theme.Descendants()) if (element.Name.LocalName == "clrScheme") { scheme = element; break; }
                    int index = Int(color.Attribute("theme"));
                    // Theme color indices are lt1,dk1,lt2,dk2,accent1...;
                    // clrScheme XML elements are dk1,lt1,dk2,lt2,accent1....
                    if (index >= 0 && index < 4) index ^= 1;
                    if (scheme != null)
                    {
                        int i = 0;
                        foreach (var item in scheme.Elements())
                        {
                            if (i++ != index) continue;
                            foreach (var actual in item.Elements()) rgb = (string)actual.Attribute("lastClr") ?? (string)actual.Attribute("val");
                            break;
                        }
                    }
                }
                if (rgb == null && color.Attribute("indexed") != null)
                {
                    int index = Int(color.Attribute("indexed"));
                    var colors = Document.Root.Element(ns + "colors")?.Element(ns + "indexedColors");
                    if (colors != null)
                    {
                        int i = 0;
                        foreach (var item in colors.Elements()) if (i++ == index) { rgb = (string)item.Attribute("rgb"); break; }
                    }
                    if (rgb == null && index >= 0 && index < Indexed.Length) rgb = Indexed[index];
                    if (rgb == null && index == 64) rgb = "000000";
                    if (rgb == null && index == 65) rgb = "FFFFFF";
                }
                uint argb;
                if (rgb == null || !uint.TryParse(rgb, System.Globalization.NumberStyles.HexNumber, Invariant, out argb)) return fallback;
                if (rgb.Length == 6) argb |= 0xff000000U;
                var result = System.Drawing.Color.FromArgb(unchecked((int)argb));
                double tint;
                if (double.TryParse((string)color.Attribute("tint"), System.Globalization.NumberStyles.Float, Invariant, out tint) && tint != 0)
                    result = Tint(result, tint);
                return result;
            }
        }

        private static string Argb(object value)
        { return unchecked((uint)((System.Drawing.Color)value).ToArgb()).ToString("X8", Invariant); }
        private static readonly string[] Indexed = {
            "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
            "000000","FFFFFF","FF0000","00FF00","0000FF","FFFF00","FF00FF","00FFFF",
            "800000","008000","000080","808000","800080","008080","C0C0C0","808080",
            "9999FF","993366","FFFFCC","CCFFFF","660066","FF8080","0066CC","CCCCFF",
            "000080","FF00FF","FFFF00","00FFFF","800080","800000","008080","0000FF",
            "00CCFF","CCFFFF","CCFFCC","FFFF99","99CCFF","FF99CC","CC99FF","FFCC99",
            "3366FF","33CCCC","99CC00","FFCC00","FF9900","FF6600","666699","969696",
            "003366","339966","003300","333300","993300","993366","333399","333333" };
        private static string UnderlineName(ExcelUnderline value)
        {
            switch (value) { case ExcelUnderline.None:return null; case ExcelUnderline.Single:return "single";
                case ExcelUnderline.Double:return "double"; case ExcelUnderline.SingleAccounting:return "singleAccounting";
                case ExcelUnderline.DoubleAccounting:return "doubleAccounting"; default:throw new System.ArgumentOutOfRangeException(nameof(value)); }
        }
        private static ExcelUnderline UnderlineValue(string value)
        {
            switch(value) { case null:case "single":return ExcelUnderline.Single;case "none":return ExcelUnderline.None;
                case "double":return ExcelUnderline.Double;case "singleAccounting":return ExcelUnderline.SingleAccounting;
                case "doubleAccounting":return ExcelUnderline.DoubleAccounting;default:throw new System.NotSupportedException("Неизвестное подчёркивание: " + value); }
        }
        private static readonly string[] Horizontals = { "general","left","center","right","fill","justify","centerContinuous","distributed" };
        private static readonly string[] Verticals = { "top","center","bottom","justify","distributed" };
        private static readonly string[] BorderNames = { null,"thin","medium","dashed","dotted","thick","double","hair","mediumDashed","dashDot","mediumDashDot","dashDotDot","mediumDashDotDot","slantDashDot" };
        private static string HorizontalName(ExcelHAlign value)
        { if ((uint)value >= Horizontals.Length) throw new System.ArgumentOutOfRangeException(nameof(value)); return Horizontals[(int)value]; }
        private static string VerticalName(ExcelVAlign value)
        { if ((uint)value >= Verticals.Length) throw new System.ArgumentOutOfRangeException(nameof(value)); return Verticals[(int)value]; }
        private static string BorderName(ExcelLineStyle value)
        { if ((uint)value >= BorderNames.Length) throw new System.ArgumentOutOfRangeException(nameof(value)); return BorderNames[(int)value]; }
        private static ExcelHAlign HorizontalValue(string value)
        { if (value == null) return ExcelHAlign.HAlignGeneral; int i=System.Array.IndexOf(Horizontals,value);if(i<0)throw new System.NotSupportedException("Неизвестное выравнивание: "+value);return (ExcelHAlign)i; }
        private static ExcelVAlign VerticalValue(string value)
        { if (value == null) return ExcelVAlign.VAlignBottom;int i=System.Array.IndexOf(Verticals,value);if(i<0)throw new System.NotSupportedException("Неизвестное выравнивание: "+value);return (ExcelVAlign)i; }
        private static System.Drawing.Color Tint(System.Drawing.Color color, double tint)
        {
            // OOXML tint changes HLS luminance, leaving hue and saturation intact.
            double r=color.R/255.0,g=color.G/255.0,b=color.B/255.0;
            double max=System.Math.Max(r,System.Math.Max(g,b)),min=System.Math.Min(r,System.Math.Min(g,b));
            double l=(max+min)/2,h=0,s=0,d=max-min;
            if(d!=0){s=l>0.5?d/(2-max-min):d/(max+min);h=max==r?(g-b)/d+(g<b?6:0):max==g?(b-r)/d+2:(r-g)/d+4;h/=6;}
            l=tint<0?l*(1+tint):l*(1-tint)+tint;l=System.Math.Max(0,System.Math.Min(1,l));
            double q=l<0.5?l*(1+s):l+s-l*s,p=2*l-q;
            return System.Drawing.Color.FromArgb(color.A,Channel(Hue(p,q,h+1.0/3)),Channel(Hue(p,q,h)),Channel(Hue(p,q,h-1.0/3)));
        }
        private static double Hue(double p,double q,double t)
        {if(t<0)t+=1;if(t>1)t-=1;if(t<1.0/6)return p+(q-p)*6*t;if(t<0.5)return q;if(t<2.0/3)return p+(q-p)*(2.0/3-t)*6;return p;}
        private static int Channel(double value)
        {return (int)System.Math.Round(System.Math.Max(0,System.Math.Min(1,value))*255,System.MidpointRounding.AwayFromZero);}
    }
}

namespace Listora.Spreadsheets
{
    // Значения соответствуют индексам цветовой палитры Excel.
    public enum ExcelKnownColors
    {
        Black = 0, White = 1, Red = 2, LightGreen = 3, Blue = 4, Yellow = 5, Magenta = 6, Cyan = 7,
        Custom0 = 8, Custom1 = 9, WhiteCustom = 9, Custom2 = 10, Red2 = 10, Custom3 = 11, Bright_green = 11,
        Custom4 = 12, BlueCustom = 12, Custom5 = 13, YellowCustom = 13, Custom6 = 14, Pink = 14,
        Custom7 = 15, Turquoise = 15, Custom8 = 16, Dark_red = 16, Custom9 = 17, Green = 17,
        Custom10 = 18, Dark_blue = 18, Custom11 = 19, Dark_yellow = 19, Custom12 = 20, Violet = 20,
        Custom13 = 21, Teal = 21, Custom14 = 22, Grey_25_percent = 22, Custom15 = 23, Grey_50_percent = 23,
        Custom16 = 24, Custom17 = 25, Custom18 = 26, Custom19 = 27, Custom20 = 28, Custom21 = 29,
        Custom22 = 30, Custom23 = 31, Custom24 = 32, Custom25 = 33, Custom26 = 34, Custom27 = 35,
        Custom28 = 36, Custom29 = 37, Custom30 = 38, Custom31 = 39, Custom32 = 40, Sky_blue = 40,
        Custom33 = 41, Light_turquoise = 41, Custom34 = 42, Light_green = 42, Custom35 = 43, Light_yellow = 43,
        Custom36 = 44, Pale_blue = 44, Custom37 = 45, Rose = 45, Custom38 = 46, Lavender = 46,
        Custom39 = 47, Tan = 47, Custom40 = 48, Light_blue = 48, Custom41 = 49, Aqua = 49,
        Custom42 = 50, Lime = 50, Custom43 = 51, Gold = 51, Custom44 = 52, Light_orange = 52,
        Custom45 = 53, Orange = 53, Custom46 = 54, Blue_grey = 54, Custom47 = 55, Grey_40_percent = 55,
        Custom48 = 56, Dark_teal = 56, Custom49 = 57, Sea_green = 57, Custom50 = 58, Dark_green = 58,
        Custom51 = 59, Olive_green = 59, Custom52 = 60, Brown = 60, Custom53 = 61, Plum = 61,
        Custom54 = 62, Indigo = 62, Custom55 = 63, Grey_80_percent = 63, Custom56 = 64, BlackCustom = 64,
        None = 65
    }

    public enum ExcelBordersIndex
    {
        DiagonalDown = 5,
        DiagonalUp = 6,
        EdgeLeft = 7,
        EdgeTop = 8,
        EdgeBottom = 9,
        EdgeRight = 10
    }

    public sealed partial class ListoraCellStyle
    {
        private ListoraBorders namedStyleBorders;

        public ExcelKnownColors ColorIndex
        {
            get => ReadFormatting().BackgroundIndex;
            set => PatchFormatting("BackgroundIndex", CompatStyleValue.CheckColor(value));
        }

        public void SetColor(Color color) => Color = color;
        public ListoraBorders Borders => range?.Borders ?? (namedStyleBorders ??= new ListoraBorders(
            index => ReadFormatting().BorderEdges?[(int)index - 5] ??
                new CompatBorderInfo { Color = System.Drawing.Color.Black },
            (index, suffix, value) => PatchFormatting(CompatStyleValue.BorderProperty(index) + suffix, value)));
    }

    public sealed partial class ListoraFont
    {
        public ExcelKnownColors Color
        {
            get => ReadFormatting().FontColorIndex;
            set => PatchFormatting("FontColorIndex", CompatStyleValue.CheckColor(value));
        }
    }

    public sealed partial class ListoraRange
    {
        private ListoraBorders borders;

        public ListoraBorders Borders => borders ??= new ListoraBorders(this);

        internal void PatchBorder(ExcelBordersIndex index, string suffix, object value)
        {
            // Индекс задаёт сторону каждой ячейки диапазона. Для периметра используется BorderAround.
            Patch(CompatStyleValue.BorderProperty(index) + suffix, value);
        }

        internal CompatBorderInfo ReadBorder(ExcelBordersIndex index) => ReadStyle().BorderEdges[(int)index - 5];
    }

    public sealed class ListoraBorder
    {
        private readonly ListoraBorders borders;
        private readonly ExcelBordersIndex index;

        internal ListoraBorder(ListoraBorders borders, ExcelBordersIndex index)
        {
            this.borders = borders;
            this.index = index;
        }

        public ExcelLineStyle LineStyle
        {
            get => borders.Read(index).LineStyle;
            set => borders.Patch(index, "", CompatStyleValue.CheckLine(value));
        }

        public ExcelKnownColors Color
        {
            get => borders.Read(index).ColorIndex;
            set => borders.Patch(index, "Color", CompatStyleValue.CheckColor(value));
        }

        public Color ColorRGB
        {
            get => borders.Read(index).Color;
            set => borders.Patch(index, "Color", value);
        }
    }

    public sealed class ListoraBorders : IReadOnlyCollection<ListoraBorder>
    {
        private readonly Func<ExcelBordersIndex, CompatBorderInfo> read;
        private readonly Action<ExcelBordersIndex, string, object> patch;

        internal ListoraBorders(ListoraRange range) : this(range.ReadBorder, range.PatchBorder) { }

        internal ListoraBorders(Func<ExcelBordersIndex, CompatBorderInfo> read, Action<ExcelBordersIndex, string, object> patch)
        {
            this.read = read;
            this.patch = patch;
        }

        internal CompatBorderInfo Read(ExcelBordersIndex index) => read(index);
        internal void Patch(ExcelBordersIndex index, string suffix, object value) => patch(index, suffix, value);

        public int Count => 6;

        public ListoraBorder this[ExcelBordersIndex index]
        {
            get
            {
                CompatStyleValue.BorderProperty(index);
                return new ListoraBorder(this, index);
            }
        }

        public ExcelLineStyle LineStyle
        {
            get => this[ExcelBordersIndex.EdgeLeft].LineStyle;
            set => ApplyToAll(border => border.LineStyle = value);
        }

        public ExcelLineStyle Value { get => LineStyle; set => LineStyle = value; }

        public ExcelKnownColors Color
        {
            get => this[ExcelBordersIndex.EdgeLeft].Color;
            set => ApplyToAll(border => border.Color = value);
        }

        public Color ColorRGB
        {
            get => this[ExcelBordersIndex.EdgeLeft].ColorRGB;
            set => ApplyToAll(border => border.ColorRGB = value);
        }

        private void ApplyToAll(Action<ListoraBorder> action)
        {
            foreach (var border in this)
                action(border);
        }

        public IEnumerator<ListoraBorder> GetEnumerator()
        {
            for (int edge = (int)ExcelBordersIndex.DiagonalDown; edge <= (int)ExcelBordersIndex.EdgeRight; edge++)
                yield return this[(ExcelBordersIndex)edge];
        }

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }

    internal static class CompatStyleValue
    {
        internal static ExcelKnownColors CheckColor(ExcelKnownColors value)
        {
            if ((uint)value > (uint)ExcelKnownColors.None)
                throw new ArgumentOutOfRangeException(nameof(value));
            return value;
        }

        internal static ExcelLineStyle CheckLine(ExcelLineStyle value)
        {
            if (!Enum.IsDefined(typeof(ExcelLineStyle), value))
                throw new ArgumentOutOfRangeException(nameof(value));
            return value;
        }

        internal static string BorderProperty(ExcelBordersIndex index)
        {
            switch (index)
            {
                case ExcelBordersIndex.DiagonalDown: return "BorderDiagonalDown";
                case ExcelBordersIndex.DiagonalUp: return "BorderDiagonalUp";
                case ExcelBordersIndex.EdgeLeft: return "BorderLeft";
                case ExcelBordersIndex.EdgeTop: return "BorderTop";
                case ExcelBordersIndex.EdgeBottom: return "BorderBottom";
                case ExcelBordersIndex.EdgeRight: return "BorderRight";
                default: throw new ArgumentOutOfRangeException(nameof(index));
            }
        }
    }

    internal struct CompatBorderInfo
    {
        internal ExcelLineStyle LineStyle;
        internal ExcelKnownColors ColorIndex;
        internal Color Color;
    }

    internal sealed partial class StyleInfo
    {
        internal ExcelKnownColors BackgroundIndex { get; set; }
        internal ExcelKnownColors FontColorIndex { get; set; }
        internal CompatBorderInfo[] BorderEdges { get; set; }
    }

    internal static partial class PackageStyles
    {
        internal sealed partial class StyleTable
        {
            private bool TryChangeCompat(XElement xf, XElement original, string property, object value)
            {
                switch (property)
                {
                    case "BackgroundIndex":
                        var index = (ExcelKnownColors)value;
                        var fill = new XElement(Item(fillList, EffectiveId(original, "fillId")));
                        fill.RemoveNodes();
                        fill.Add(index == ExcelKnownColors.None
                            ? new XElement(ns + "patternFill", new XAttribute("patternType", "none"))
                            : new XElement(ns + "patternFill", new XAttribute("patternType", "solid"),
                                CompatColorElement("fgColor", index, fillColor: true),
                                new XElement(ns + "bgColor", new XAttribute("indexed", 64))));
                        xf.SetAttributeValue("fillId", Add(fills, fillList, fillIds, fill));
                        xf.SetAttributeValue("applyFill", "1");
                        return true;
                    case "FontColorIndex":
                        var font = new XElement(Item(fontList, EffectiveId(original, "fontId")));
                        var old = font.Element(ns + "color");
                        var replacement = CompatColorElement("color", value);
                        if (old == null) InsertFontProperty(font, replacement); else old.ReplaceWith(replacement);
                        xf.SetAttributeValue("fontId", Add(fonts, fontList, fontIds, font));
                        xf.SetAttributeValue("applyFont", "1");
                        return true;
                }

                if (!property.StartsWith("Border", StringComparison.Ordinal)) return false;
                bool colorOnly = property.EndsWith("Color", StringComparison.Ordinal);
                string key = property.Substring(6, property.Length - 6 - (colorOnly ? 5 : 0));
                string sideName = CompatBorderSide(key, out string diagonal);
                if (sideName == null) return false;

                var border = new XElement(Item(borderList, EffectiveId(original, "borderId")));
                var side = border.Element(ns + sideName);
                if (!colorOnly && (ExcelLineStyle)value == ExcelLineStyle.None)
                {
                    if (diagonal == null)
                    {
                        string existing = (string)side?.Attribute("style");
                        if (existing == null || existing == "none") return true;
                    }
                    else
                    {
                        if (!Bool((string)border.Attribute(diagonal))) return true;
                        border.SetAttributeValue(diagonal, null);
                        string otherDiagonal = diagonal == "diagonalUp" ? "diagonalDown" : "diagonalUp";
                        if (Bool((string)border.Attribute(otherDiagonal)))
                        {
                            SaveCompatBorder(xf, border);
                            return true;
                        }
                    }
                }

                if (side == null)
                {
                    side = new XElement(ns + sideName);
                    InsertCompatBorderSide(border, side);
                }
                if (colorOnly)
                {
                    var previousColor = side.Element(ns + "color");
                    var replacement = CompatColorElement("color", value);
                    if (previousColor == null) side.AddFirst(replacement); else previousColor.ReplaceWith(replacement);
                }
                else
                {
                    side.SetAttributeValue("style", BorderName((ExcelLineStyle)value));
                    if (diagonal != null && (ExcelLineStyle)value != ExcelLineStyle.None)
                        border.SetAttributeValue(diagonal, "1");
                }
                SaveCompatBorder(xf, border);
                return true;
            }

            private XElement CompatColorElement(string name, object value, bool fillColor = false)
            {
                if (value is ExcelKnownColors color)
                {
                    int index = (int)color;
                    if (color == ExcelKnownColors.Black)
                        index = (int)ExcelKnownColors.BlackCustom;
                    else if (!fillColor && index < (int)ExcelKnownColors.Custom0)
                        index += (int)ExcelKnownColors.Custom0;
                    return new XElement(ns + name, new XAttribute("indexed", index));
                }
                return new XElement(ns + name, ((Color)value).IsEmpty
                    ? new XAttribute("auto", "1")
                    : new XAttribute("rgb", Argb(value)));
            }

            private void SaveCompatBorder(XElement xf, XElement border)
            {
                xf.SetAttributeValue("borderId", Add(borders, borderList, borderIds, border));
                xf.SetAttributeValue("applyBorder", "1");
            }

            private static string CompatBorderSide(string name, out string diagonal)
            {
                diagonal = null;
                switch (name)
                {
                    case "Left": return "left";
                    case "Right": return "right";
                    case "Top": return "top";
                    case "Bottom": return "bottom";
                    case "DiagonalUp": diagonal = "diagonalUp"; return "diagonal";
                    case "DiagonalDown": diagonal = "diagonalDown"; return "diagonal";
                    default: return null;
                }
            }

            private static readonly string[] CompatBorderOrder =
                { "start", "end", "left", "right", "top", "bottom", "diagonal", "vertical", "horizontal", "extLst" };

            private void InsertCompatBorderSide(XElement border, XElement side)
            {
                int position = Array.IndexOf(CompatBorderOrder, side.Name.LocalName);
                for (int i = position + 1; i < CompatBorderOrder.Length; i++)
                {
                    var next = border.Element(ns + CompatBorderOrder[i]);
                    if (next == null) continue;
                    next.AddBeforeSelf(side);
                    return;
                }
                border.Add(side);
            }

            private StyleInfo FillCompatStyle(StyleInfo info, XElement font, XElement pattern, XElement xf)
            {
                info.FontColorIndex = ReadCompatColorIndex(font.Element(ns + "color"), info.FontColor);
                info.BackgroundIndex = info.Background.IsEmpty
                    ? ExcelKnownColors.None
                    : ReadCompatColorIndex(pattern?.Element(ns + "fgColor"), info.Background);
                var border = Item(borderList, EffectiveId(xf, "borderId"));
                info.BorderEdges = new CompatBorderInfo[6];
                for (int i = 0; i < info.BorderEdges.Length; i++)
                {
                    var index = (ExcelBordersIndex)(i + 5);
                    string name = CompatBorderSide(CompatStyleValue.BorderProperty(index).Substring(6), out string diagonal);
                    var side = border.Element(ns + name);
                    string line = diagonal != null && !Bool((string)border.Attribute(diagonal))
                        ? null : (string)side?.Attribute("style");
                    var colorElement = side?.Element(ns + "color");
                    var color = ReadColor(colorElement, Color.Black);
                    int lineIndex = Array.IndexOf(BorderNames, line);
                    info.BorderEdges[i] = new CompatBorderInfo
                    {
                        LineStyle = lineIndex < 0 ? ExcelLineStyle.None : (ExcelLineStyle)lineIndex,
                        Color = color,
                        ColorIndex = ReadCompatColorIndex(colorElement, color)
                    };
                }
                return info;
            }

            private ExcelKnownColors ReadCompatColorIndex(XElement element, Color color)
            {
                if (element?.Attribute("indexed") != null)
                {
                    int index = Int(element.Attribute("indexed"));
                    if ((uint)index <= (uint)ExcelKnownColors.None) return (ExcelKnownColors)index;
                }
                if (color.IsEmpty || Bool((string)element?.Attribute("auto"))) return ExcelKnownColors.None;

                string rgb = (color.ToArgb() & 0xffffff).ToString("X6", CultureInfo.InvariantCulture);
                var palette = Document.Root.Element(ns + "colors")?.Element(ns + "indexedColors");
                if (palette != null)
                {
                    int index = 0;
                    foreach (var entry in palette.Elements())
                    {
                        string entryRgb = (string)entry.Attribute("rgb");
                        if (index < Indexed.Length && entryRgb != null && entryRgb.EndsWith(rgb, StringComparison.OrdinalIgnoreCase))
                            return (ExcelKnownColors)index;
                        index++;
                    }
                    return ExcelKnownColors.None;
                }
                int match = Array.IndexOf(Indexed, rgb);
                return match >= 0 ? (ExcelKnownColors)match : ExcelKnownColors.None;
            }
        }
    }
}

namespace Listora.Spreadsheets
{
    using System.IO.Compression;
    using System.Text;
    using System.Xml.Linq;

    [Flags]
    public enum ExcelFindType
    {
        Text = 1, Formula = 2, FormulaStringValue = 4, Error = 8,
        Number = 16, FormulaValue = 32, Values = 64, Comments = 128
    }

    [Flags]
    public enum ExcelCopyRangeOptions
    {
        None = 0, UpdateFormulas = 1, UpdateMerges = 2, CopyStyles = 4,
        CopyShapes = 8, CopyErrorIndicators = 16, CopyConditionalFormats = 32,
        CopyDataValidations = 64, All = 127, CopyValueAndSourceFormatting = 256
    }

    public sealed partial class ListoraRange
    {
        public ListoraRange FindFirst(string findValue, ExcelFindType flags)
        {
            if (findValue == null)
                throw new ArgumentNullException(nameof(findValue));
            if (flags != ExcelFindType.Text && flags != ExcelFindType.Formula)
                throw new NotSupportedException("Поддерживается поиск текста и текста формул.");

            Regex wildcard = BuildSearchPattern(findValue);
            for (int row = Row; row <= LastRow; row++)
            {
                for (int column = Column; column <= LastColumn; column++)
                {
                    string value = flags == ExcelFindType.Text ? ReadText(row, column) : ReadFormula(row, column);
                    if (value == null)
                        continue;
                    bool match = wildcard == null
                        ? value.IndexOf(findValue, StringComparison.OrdinalIgnoreCase) >= 0
                        : wildcard.IsMatch(value);
                    if (match)
                        return new ListoraRange(worksheet, row, column, row, column);
                }
            }
            return null;
        }

        private static Regex BuildSearchPattern(string text)
        {
            if (text.IndexOfAny(new[] { '*', '?', '~' }) < 0)
                return null;
            var pattern = new StringBuilder();
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '~' && i + 1 < text.Length && "*?~".IndexOf(text[i + 1]) >= 0)
                    pattern.Append(Regex.Escape(text[++i].ToString()));
                else if (ch == '*')
                    pattern.Append(".*");
                else if (ch == '?')
                    pattern.Append('.');
                else
                    pattern.Append(Regex.Escape(ch.ToString()));
            }
            return new Regex(pattern.ToString(), RegexOptions.IgnoreCase | RegexOptions.CultureInvariant |
                RegexOptions.Singleline, TimeSpan.FromSeconds(1));
        }

        public ListoraRange CopyTo(IRange destination, ExcelCopyRangeOptions options)
        {
            if (destination == null)
                throw new ArgumentNullException(nameof(destination));
            if (options != ExcelCopyRangeOptions.All)
                throw new NotSupportedException("Поддерживается режим копирования ExcelCopyRangeOptions.All.");
            if (!(destination is ListoraRange target))
                throw new ArgumentException("Диапазон назначения должен принадлежать Listora.", nameof(destination));
            if (ReferenceEquals(worksheet, target.worksheet))
                return CopyTo(target.Row, target.Column);
            if (!ReferenceEquals(worksheet.Book, target.worksheet.Book))
                throw new NotSupportedException("Копирование диапазонов между книгами не поддерживается.");

            int lastRow = target.Row + LastRow - Row;
            int lastColumn = target.Column + LastColumn - Column;
            if (lastRow > ListoraWorksheetRange.MaxRow || lastColumn > ListoraWorksheetRange.MaxColumn)
                throw new ArgumentOutOfRangeException(nameof(destination), "Копия выходит за пределы листа.");

            worksheet.Book.CopyRangeAcrossSheets(worksheet.Name, Row, Column, LastRow, LastColumn,
                target.worksheet.Name, target.Row, target.Column);
            return new ListoraRange(target.worksheet, target.Row, target.Column, lastRow, lastColumn);
        }
    }

    public sealed partial class ListoraWorksheet
    {
        public ListoraRange FindFirst(string findValue, ExcelFindType flags) => UsedRange.FindFirst(findValue, flags);

        public void SaveAs(string fileName, string separator, Encoding encoding)
        {
            ValidateExport(separator, encoding);
            if (fileName == null)
                throw new ArgumentNullException(nameof(fileName));
            using (var stream = File.Create(fileName))
                SaveAs(stream, separator, encoding);
        }

        public void SaveAs(Stream stream, string separator) => SaveAs(stream, separator, new UTF8Encoding(false));

        public void SaveAs(Stream stream, string separator, Encoding encoding)
        {
            if (stream == null)
                throw new ArgumentNullException(nameof(stream));
            ValidateExport(separator, encoding);
            Book.FlushStyles();
            var used = UsedRange;
            var native = RawSheet;
            using (var writer = new StreamWriter(stream, encoding, 4096, leaveOpen: true))
            {
                writer.NewLine = "\r\n";
                if (Book.GetBounds(this).Bottom == 0)
                    return;
                for (int row = used.Row; row <= used.LastRow; row++)
                {
                    for (int column = used.Column; column <= used.LastColumn; column++)
                    {
                        if (column > used.Column)
                            writer.Write(separator);
                        WriteDelimitedField(writer, native.GetText(row, column), separator);
                    }
                    writer.WriteLine();
                }
            }
        }

        private static void ValidateExport(string separator, Encoding encoding)
        {
            if (string.IsNullOrEmpty(separator) || separator.IndexOfAny(new[] { '\r', '\n', '"' }) >= 0)
                throw new ArgumentException("Укажите разделитель полей без кавычек и перевода строки.", nameof(separator));
            if (encoding == null)
                throw new ArgumentNullException(nameof(encoding));
        }

        private static void WriteDelimitedField(TextWriter writer, string value, string separator)
        {
            if (string.IsNullOrEmpty(value))
                return;
            if (value.IndexOf(separator, StringComparison.Ordinal) < 0 && value.IndexOfAny(new[] { '"', '\r', '\n' }) < 0)
            {
                writer.Write(value);
                return;
            }
            writer.Write('"');
            writer.Write(value.Replace("\"", "\"\""));
            writer.Write('"');
        }
    }

    public sealed partial class ListoraWorkbook
    {
        internal void CopyRangeAcrossSheets(string source, int top, int left, int bottom, int right,
            string destination, int row, int column)
        {
            EnsureStyleFile();
            FlushStyles();
            string activeSheet = книга.ActiveSheet.Name;
            книга.SaveAs(рабочийПуть);
            PackageStyles.CopyRange(рабочийПуть, source, top, left, bottom, right, destination, row, column);
            книга.Open(рабочийПуть);
            книга.SetActiveSheet(activeSheet);
            Generation++;
        }
    }

    internal static partial class PackageStyles
    {
        internal static void CopyRange(string path, string source, int top, int left, int bottom, int right,
            string destination, int row, int column)
        {
            string staged = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.Copy(path, staged);
                using (var stream = File.Open(staged, FileMode.Open, FileAccess.ReadWrite))
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Update))
                {
                    var package = new Package(zip);
                    var from = package.GetSheet(source);
                    var to = package.GetSheet(destination);
                    from.ExpandShared();
                    to.ExpandShared();
                    CopyCellsAndMerges(from, to, top, left, bottom, right, row, column, crossSheet: true);
                    to.UpdateDimension();
                    package.RequestCalculation();
                    package.Save();
                    package.SaveStructure(zip);
                }
                File.Move(staged, path, overwrite: true);
            }
            finally
            {
                if (File.Exists(staged))
                    File.Delete(staged);
            }
        }

        private static void CopyCellsAndMerges(Sheet source, Sheet target, int top, int left, int bottom, int right,
            int row, int column, bool crossSheet = false)
        {
            var ns = source.Document.Root.Name.Namespace;
            var extraParts = new HashSet<string>(StringComparer.Ordinal)
            {
                "conditionalFormatting", "dataValidations", "drawing", "legacyDrawing", "oleObjects",
                "controls", "tableParts", "hyperlinks", "picture"
            };
            if (crossSheet && source.Document.Root.Elements().Any(e => extraParts.Contains(e.Name.LocalName)))
                throw new NotSupportedException("Межлистовое копирование поддерживает ячейки, стили и объединения без дополнительных объектов листа.");

            var sourceArea = (Top: top, Left: left, Bottom: bottom, Right: right);
            var targetArea = (Top: row, Left: column, Bottom: row + bottom - top, Right: column + right - left);
            var sourceCells = CellElements(source.Document);
            var targetCells = CellElements(target.Document);
            var sourceMerges = MergesWithin(source.Document, sourceArea);
            var oldMerges = MergesWithin(target.Document, targetArea);

            foreach (var cell in sourceCells)
            {
                if (cell.Key.Row >= top && cell.Key.Row <= bottom && cell.Key.Column >= left && cell.Key.Column <= right &&
                    cell.Value.Element(ns + "f") is XElement formula &&
                    ((string)formula.Attribute("t") ?? "normal") != "normal")
                    throw new NotSupportedException("Копирование формул массива или таблицы данных не поддерживается.");
            }

            for (int fromRow = top; fromRow <= bottom; fromRow++)
            {
                for (int fromColumn = left; fromColumn <= right; fromColumn++)
                {
                    int toRow = row + fromRow - top;
                    int toColumn = column + fromColumn - left;
                    sourceCells.TryGetValue((fromRow, fromColumn), out var original);
                    int style = source.StyleAt(fromRow, fromColumn);
                    if (original == null && !targetCells.ContainsKey((toRow, toColumn)) && target.StyleAt(toRow, toColumn) == style)
                        continue;

                    XElement copied = target.Cell(toRow, toColumn);
                    string address = (string)copied.Attribute("r");
                    copied.RemoveAttributes();
                    copied.RemoveNodes();
                    copied.SetAttributeValue("r", address);
                    if (original != null)
                    {
                        foreach (var attribute in original.Attributes())
                            if (attribute.Name.LocalName != "r" && attribute.Name.LocalName != "s")
                                copied.Add(new XAttribute(attribute));
                        copied.Add(original.Elements().Select(e => new XElement(e)));
                        var copiedFormula = copied.Element(ns + "f");
                        if (copiedFormula != null)
                        {
                            copiedFormula.Value = SortFormula.Shift(copiedFormula.Value, toRow - fromRow, toColumn - fromColumn);
                            copied.Element(ns + "v")?.Remove();
                        }
                    }
                    if (style != 0 || target.StyleAt(toRow, toColumn) != style)
                        copied.SetAttributeValue("s", style);
                }
            }

            foreach (var merge in oldMerges)
                merge.Remove();
            XElement mergedCells = target.Document.Root.Element(ns + "mergeCells");
            if (sourceMerges.Count > 0)
            {
                if (mergedCells == null)
                {
                    mergedCells = new XElement(ns + "mergeCells");
                    var preceding = new HashSet<string>(StringComparer.Ordinal)
                    {
                        "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData", "sheetCalcPr",
                        "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate", "customSheetViews"
                    };
                    var previous = target.Document.Root.Elements().Last(e => preceding.Contains(e.Name.LocalName));
                    previous.AddAfterSelf(mergedCells);
                }
                foreach (var merge in sourceMerges)
                {
                    var area = ReadMerge(merge);
                    string start = CopyAddress(row + area.Top - top, column + area.Left - left);
                    string end = CopyAddress(row + area.Bottom - top, column + area.Right - left);
                    mergedCells.Add(new XElement(ns + "mergeCell", new XAttribute("ref", start + ":" + end)));
                }
            }
            if (mergedCells != null)
            {
                if (mergedCells.HasElements)
                    mergedCells.SetAttributeValue("count", mergedCells.Elements().Count());
                else
                    mergedCells.Remove();
            }
        }

        private static Dictionary<(int Row, int Column), XElement> CellElements(XDocument document)
        {
            var ns = document.Root.Name.Namespace;
            return document.Root.Element(ns + "sheetData").Elements(ns + "row").SelectMany(e => e.Elements(ns + "c"))
                .ToDictionary(e => CopyCoordinates((string)e.Attribute("r")));
        }

        private static List<XElement> MergesWithin(XDocument document, (int Top, int Left, int Bottom, int Right) bounds)
        {
            var ns = document.Root.Name.Namespace;
            var result = new List<XElement>();
            var merged = document.Root.Element(ns + "mergeCells");
            if (merged == null)
                return result;
            foreach (var element in merged.Elements(ns + "mergeCell"))
            {
                var area = ReadMerge(element);
                if (area.Bottom < bounds.Top || area.Top > bounds.Bottom || area.Right < bounds.Left || area.Left > bounds.Right)
                    continue;
                if (area.Top < bounds.Top || area.Left < bounds.Left || area.Bottom > bounds.Bottom || area.Right > bounds.Right)
                    throw new InvalidOperationException("Диапазон копирования частично пересекает объединение ячеек.");
                result.Add(element);
            }
            return result;
        }

        private static (int Top, int Left, int Bottom, int Right) ReadMerge(XElement element)
        {
            string[] parts = ((string)element.Attribute("ref")).Split(':');
            var first = CopyCoordinates(parts[0]);
            var last = CopyCoordinates(parts[parts.Length - 1]);
            return (first.Row, first.Column, last.Row, last.Column);
        }

        private static (int Row, int Column) CopyCoordinates(string address)
        {
            address = address.Replace("$", "").ToUpperInvariant();
            int index = 0;
            int column = 0;
            while (index < address.Length && address[index] >= 'A' && address[index] <= 'Z')
                column = column * 26 + address[index++] - 'A' + 1;
            return (int.Parse(address.Substring(index), Invariant), column);
        }

        private static string CopyAddress(int row, int column)
        {
            string letters = "";
            while (column > 0)
            {
                column--;
                letters = (char)('A' + column % 26) + letters;
                column /= 26;
            }
            return letters + row.ToString(Invariant);
        }
    }
}

namespace Listora.Spreadsheets
{
    using System;
    using System.Collections;
    using System.Collections.Generic;
    using System.Globalization;
    using System.Linq;
    using System.Text.RegularExpressions;
    using System.Xml.Linq;
    using Color = System.Drawing.Color;

    public enum SortOn { Values, CellColor, FontColor }
    public enum OrderBy { Ascending, Descending, OnTop, OnBottom }
    public enum SortOrientation { TopToBottom, LeftToRight }
    public enum SortingAlgorithms { QuickSort, HeapSort, MergeSort, InsertionSort }

    public interface IDataSort
    {
        IRange SortRange { get; set; }
        ISortFields SortFields { get; }
        bool HasHeader { get; set; }
        bool IsCaseSensitive { get; set; }
        SortOrientation Orientation { get; set; }
        SortingAlgorithms Algorithm { get; set; }
        void Sort();
    }

    public interface ISortFields : IReadOnlyList<ISortField>
    {
        ISortField Add(int key, SortOn sortOn, OrderBy orderBy);
        void Remove(int index);
        void Remove(ISortField field);
    }

    public interface ISortField
    {
        int Key { get; }
        SortOn SortOn { get; }
        OrderBy Order { get; }
        Color Color { get; set; }
        void SetPriority(int priority);
    }

    internal sealed class ListoraSortFields : ISortFields
    {
        private readonly List<ISortField> fields = new List<ISortField>();
        public int Count => fields.Count;
        public ISortField this[int index] => fields[index];

        public ISortField Add(int key, SortOn sortOn, OrderBy orderBy)
        {
            if (key < 0) throw new ArgumentOutOfRangeException(nameof(key));
            if (!Enum.IsDefined(typeof(SortOn), sortOn)) throw new ArgumentOutOfRangeException(nameof(sortOn));
            if (!Enum.IsDefined(typeof(OrderBy), orderBy)) throw new ArgumentOutOfRangeException(nameof(orderBy));
            if ((sortOn == SortOn.Values) != (orderBy == OrderBy.Ascending || orderBy == OrderBy.Descending))
                throw new ArgumentException("Для значений используйте Ascending/Descending, для цветов OnTop/OnBottom.", nameof(orderBy));
            var field = new Field(this, key, sortOn, orderBy);
            fields.Add(field);
            return field;
        }
        public void Remove(int index) => fields.RemoveAt(index);
        public void Remove(ISortField field) => fields.Remove(field);
        public IEnumerator<ISortField> GetEnumerator() => fields.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        private sealed class Field : ISortField
        {
            private readonly ListoraSortFields owner;
            internal Field(ListoraSortFields owner, int key, SortOn sortOn, OrderBy order)
            { this.owner = owner; Key = key; SortOn = sortOn; Order = order; }
            public int Key { get; }
            public SortOn SortOn { get; }
            public OrderBy Order { get; }
            public Color Color { get; set; }
            public void SetPriority(int priority)
            {
                if (priority < 0 || priority >= owner.Count) throw new ArgumentOutOfRangeException(nameof(priority));
                if (!owner.fields.Remove(this)) throw new InvalidOperationException("Поле удалено из сортировки.");
                owner.fields.Insert(priority, this);
            }
        }
    }

    internal sealed class ListoraDataSorter : IDataSort
    {
        private readonly ListoraWorkbook book;
        internal ListoraDataSorter(ListoraWorkbook book) => this.book = book;
        public IRange SortRange { get; set; }
        public ISortFields SortFields { get; } = new ListoraSortFields();
        public bool HasHeader { get; set; } = true;
        public bool IsCaseSensitive { get; set; }
        public SortOrientation Orientation { get; set; }
        public SortingAlgorithms Algorithm { get; set; }

        public void Sort()
        {
            if (!(SortRange is ListoraRange range) || !ReferenceEquals(range.OwnerBook, book))
                throw new ArgumentException("Укажите SortRange из текущей книги.");
            if (!Enum.IsDefined(typeof(SortOrientation), Orientation)) throw new ArgumentOutOfRangeException(nameof(Orientation));
            if (!Enum.IsDefined(typeof(SortingAlgorithms), Algorithm)) throw new ArgumentOutOfRangeException(nameof(Algorithm));
            bool byRows = Orientation == SortOrientation.TopToBottom;
            int keyCount = byRows ? range.LastColumn - range.Column + 1 : range.LastRow - range.Row + 1;
            if (SortFields.Any(field => field.Key >= keyCount))
                throw new ArgumentOutOfRangeException(nameof(SortFields), "Индекс поля начинается с нуля относительно SortRange.");
            range.Sort(byRows, HasHeader, IsCaseSensitive, SortFields.ToArray());
        }
    }

    internal sealed class RangeSort
    {
        internal readonly bool ByRows, CaseSensitive;
        internal readonly ISortField[] Fields;
        internal readonly object[][] Keys;
        internal RangeSort(bool byRows, bool caseSensitive, ISortField[] fields, object[][] keys)
        { ByRows = byRows; CaseSensitive = caseSensitive; Fields = fields; Keys = keys; }

        internal int Compare(object left, object right, ISortField field)
        {
            if (field.SortOn != SortOn.Values)
            {
                bool leftMatches = ((Color)left).ToArgb() == field.Color.ToArgb();
                bool rightMatches = ((Color)right).ToArgb() == field.Color.ToArgb();
                int comparison = rightMatches.CompareTo(leftMatches);
                return field.Order == OrderBy.OnTop ? comparison : -comparison;
            }
            int leftRank = Rank(left), rightRank = Rank(right);
            if (leftRank == 4 || rightRank == 4) return leftRank.CompareTo(rightRank);
            int result = leftRank.CompareTo(rightRank);
            if (result == 0)
            {
                if (leftRank == 0) result = ToNumber(left).CompareTo(ToNumber(right));
                else if (leftRank == 2) result = ((bool)left).CompareTo((bool)right);
                else result = CultureInfo.CurrentCulture.CompareInfo.Compare(Convert.ToString(left, CultureInfo.CurrentCulture),
                    Convert.ToString(right, CultureInfo.CurrentCulture), CaseSensitive ? CompareOptions.None : CompareOptions.IgnoreCase);
            }
            return field.Order == OrderBy.Descending ? -Math.Sign(result) : result;
        }

        private static int Rank(object value)
        {
            if (value == null || value is string text && text.Length == 0) return 4;
            if (value is DateTime || value is TimeSpan || value is byte || value is sbyte || value is short || value is ushort ||
                value is int || value is uint || value is long || value is ulong || value is float || value is double || value is decimal) return 0;
            if (value is string) return 1;
            return value is bool ? 2 : 3;
        }

        private static double ToNumber(object value)
        {
            if (value is DateTime date) return date.ToOADate();
            if (value is TimeSpan time) return time.TotalDays;
            return Convert.ToDouble(value, CultureInfo.InvariantCulture);
        }
    }

    public sealed partial class ListoraWorkbook
    {
        public IDataSort CreateDataSorter() { _ = RawWorkbook; return new ListoraDataSorter(this); }

        internal void ApplySort(StylePatch patch)
        {
            EnsureStyleFile();
            FlushStyles();
            string activeSheet = книга.ActiveSheet.Name;
            книга.SaveAs(рабочийПуть);
            PackageStyles.Apply(рабочийПуть, new[] { patch });
            книга.Open(рабочийПуть);
            книга.SetActiveSheet(activeSheet);
            Generation++;
        }
    }

    public sealed partial class ListoraRange
    {
        internal ListoraWorkbook OwnerBook => worksheet.Book;

        internal void Sort(bool byRows, bool hasHeader, bool caseSensitive, ISortField[] fields)
        {
            int start = (byRows ? Row : Column) + (hasHeader ? 1 : 0);
            int end = byRows ? LastRow : LastColumn;
            if (start >= end || fields.Length == 0) return;
            var keys = new object[end - start + 1][];
            for (int offset = 0; offset < keys.Length; offset++)
            {
                keys[offset] = new object[fields.Length];
                for (int i = 0; i < fields.Length; i++)
                {
                    var field = fields[i];
                    if (field.SortOn == SortOn.Values)
                        keys[offset][i] = byRows ? sheet.GetValue(start + offset, Column + field.Key) :
                            sheet.GetValue(Row + field.Key, start + offset);
                }
            }
            OwnerBook.ApplySort(new StylePatch
            {
                Sheet = worksheet.Name,
                Top = byRows ? start : Row,
                Left = byRows ? Column : start,
                Bottom = LastRow,
                Right = LastColumn,
                Property = "SortRange",
                Value = new RangeSort(byRows, caseSensitive, fields, keys)
            });
        }
    }

    internal static partial class PackageStyles
    {
        internal sealed partial class Package
        {
            internal void SortRange(StylePatch patch)
            {
                if (!GetSheet(patch.Sheet).SortCells(patch, Styles)) return;
                var ns = workbook.Root.Name.Namespace;
                var settings = workbook.Root.Element(ns + "calcPr");
                if (settings == null)
                {
                    settings = new XElement(ns + "calcPr");
                    var later = new HashSet<string> { "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr", "smartTagTypes",
                        "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst" };
                    var next = workbook.Root.Elements().FirstOrDefault(node => later.Contains(node.Name.LocalName));
                    if (next == null) workbook.Root.Add(settings); else next.AddBeforeSelf(settings);
                }
                settings.SetAttributeValue("fullCalcOnLoad", "1");
                changedWorkbook = true;
            }
        }

        internal sealed partial class Sheet
        {
            internal bool SortCells(StylePatch patch, StyleTable styles)
            {
                var sort = (RangeSort)patch.Value;
                int start = sort.ByRows ? patch.Top : patch.Left;
                var styleCache = new Dictionary<int, StyleInfo>();
                for (int fieldIndex = 0; fieldIndex < sort.Fields.Length; fieldIndex++)
                {
                    var field = sort.Fields[fieldIndex];
                    if (field.SortOn == SortOn.Values) continue;
                    for (int i = 0; i < sort.Keys.Length; i++)
                    {
                        int row = sort.ByRows ? start + i : patch.Top + field.Key;
                        int col = sort.ByRows ? patch.Left + field.Key : start + i;
                        int id = StyleAt(row, col);
                        if (!styleCache.TryGetValue(id, out var style)) styleCache.Add(id, style = styles.Read(id));
                        sort.Keys[i][fieldIndex] = field.SortOn == SortOn.CellColor ? style.Background : style.FontColor;
                    }
                }

                int[] source = Enumerable.Range(0, sort.Keys.Length).ToArray();
                Array.Sort(source, (a, b) =>
                {
                    for (int i = 0; i < sort.Fields.Length; i++)
                    {
                        int comparison = sort.Compare(sort.Keys[a][i], sort.Keys[b][i], sort.Fields[i]);
                        if (comparison != 0) return comparison;
                    }
                    return a.CompareTo(b);
                });
                if (source.Select((value, index) => value == index).All(equal => equal)) return false;
                int[] destination = new int[source.Length];
                for (int i = 0; i < source.Length; i++) destination[source[i]] = start + i;
                MoveSortMerges(patch, sort.ByRows, start, destination);

                var moved = new List<(int Row, int Column, XElement Cell, int Style)>();
                bool formulaMoved = false;
                for (int row = patch.Top; row <= patch.Bottom; row++)
                {
                    cells.TryGetValue(row, out var existing);
                    for (int col = patch.Left; col <= patch.Right; col++)
                    {
                        int newRow = sort.ByRows ? destination[row - start] : row;
                        int newCol = sort.ByRows ? col : destination[col - start];
                        if (row == newRow && col == newCol) continue;
                        int style = StyleAt(row, col);
                        if (existing != null && existing.TryGetValue(col, out var cell))
                        {
                            var formula = cell.Element(ns + "f");
                            if (formula != null)
                            {
                                string kind = (string)formula.Attribute("t");
                                if (kind != null && kind != "normal")
                                    throw new NotSupportedException("Сортировка общей формулы, формулы массива или таблицы данных не поддерживается.");
                                formula.Value = SortFormula.Shift(formula.Value, newRow - row, newCol - col);
                                formulaMoved = true;
                            }
                            cell.SetAttributeValue("r", Address(newRow, newCol));
                            cell.Remove();
                            existing.Remove(col);
                            moved.Add((newRow, newCol, cell, style));
                        }
                        else moved.Add((newRow, newCol, null, style));
                    }
                }

                foreach (var item in moved.OrderBy(cell => cell.Row).ThenBy(cell => cell.Column))
                {
                    if (item.Cell == null)
                    {
                        SetStyleIfDifferent(item.Row, item.Column, item.Style);
                        continue;
                    }
                    if (item.Cell.Attribute("s") != null || StyleAt(item.Row, item.Column) != item.Style)
                        item.Cell.SetAttributeValue("s", item.Style);
                    Cell(item.Row, item.Column).ReplaceWith(item.Cell);
                    cells[item.Row][item.Column] = item.Cell;
                }
                return formulaMoved;
            }

            private void MoveSortMerges(StylePatch patch, bool byRows, int start, int[] destination)
            {
                var merges = Document.Root.Element(ns + "mergeCells");
                if (merges == null) return;
                foreach (var merge in merges.Elements(ns + "mergeCell"))
                {
                    string[] reference = ((string)merge.Attribute("ref")).Split(':');
                    string first = reference[0], last = reference[reference.Length - 1];
                    int top = SortFormula.Row(first), bottom = SortFormula.Row(last), left = Column(first), right = Column(last);
                    if (bottom < patch.Top || top > patch.Bottom || right < patch.Left || left > patch.Right) continue;
                    if (top < patch.Top || bottom > patch.Bottom || left < patch.Left || right > patch.Right)
                        throw new InvalidOperationException("Объединение частично пересекает область сортировки.");
                    int begin = byRows ? top : left, end = byRows ? bottom : right;
                    int delta = destination[begin - start] - begin;
                    for (int position = begin; position <= end; position++)
                        if (destination[position - start] != position + delta)
                            throw new InvalidOperationException("Сортировка разделяет объединённые ячейки.");
                    if (delta != 0)
                        merge.SetAttributeValue("ref", byRows ? Address(top + delta, left) + ":" + Address(bottom + delta, right) :
                            Address(top, left + delta) + ":" + Address(bottom, right + delta));
                }
            }
        }
    }

    internal static class SortFormula
    {
        private static readonly Regex Tokens = new Regex(
            @"""(?:[^""]|"")*""|'(?:[^']|'')*'|\[[^\[\]]*\]|(?<![\w.])(?<column>\$?[A-Za-z]{1,3})(?<row>\$?[1-9][0-9]{0,6})(?![\w.!(])|(?<![\w.])(?<left>\$?[A-Za-z]{1,3}):(?<right>\$?[A-Za-z]{1,3})(?![\w.])|(?<![\w.])(?<top>\$?[1-9][0-9]{0,6}):(?<bottom>\$?[1-9][0-9]{0,6})(?![\w.])",
            RegexOptions.CultureInvariant);

        internal static string Shift(string formula, int rowDelta, int columnDelta)
        {
            return Tokens.Replace(formula, match =>
            {
                if (match.Groups["column"].Success)
                {
                    string column = ShiftColumn(match.Groups["column"].Value, columnDelta);
                    string row = ShiftRow(match.Groups["row"].Value, rowDelta);
                    if (column == null || row == null) return "#REF!";
                    return column + row;
                }
                if (match.Groups["left"].Success)
                    return (ShiftColumn(match.Groups["left"].Value, columnDelta) ?? "#REF!") + ":" +
                        (ShiftColumn(match.Groups["right"].Value, columnDelta) ?? "#REF!");
                if (match.Groups["top"].Success)
                    return (ShiftRow(match.Groups["top"].Value, rowDelta) ?? "#REF!") + ":" +
                        (ShiftRow(match.Groups["bottom"].Value, rowDelta) ?? "#REF!");
                return match.Value;
            });
        }

        internal static int Row(string reference)
        {
            int index = 0;
            while (index < reference.Length && !char.IsDigit(reference[index])) index++;
            return int.Parse(reference.Substring(index), CultureInfo.InvariantCulture);
        }
        private static string ShiftRow(string value, int delta)
        {
            if (value[0] == '$') return value;
            int row = int.Parse(value, CultureInfo.InvariantCulture) + delta;
            return row >= 1 && row <= 1048576 ? row.ToString(CultureInfo.InvariantCulture) : null;
        }
        private static string ShiftColumn(string value, int delta)
        {
            if (value[0] == '$' || delta == 0) return value;
            int column = 0;
            foreach (char letter in value) column = column * 26 + char.ToUpperInvariant(letter) - 'A' + 1;
            column += delta;
            if (column < 1 || column > 16384) return null;
            string result = "";
            while (column > 0) { column--; result = (char)('A' + column % 26) + result; column /= 26; }
            return result;
        }
    }

    public interface IStyle
    {
        string Name { get; }
        bool BuiltIn { get; }
        bool IsInitialized { get; }
        ListoraFont Font { get; }
        ListoraBorders Borders { get; }
        bool WrapText { get; set; }
        bool Locked { get; set; }
        Color Color { get; set; }
        ExcelKnownColors ColorIndex { get; set; }
        ExcelHAlign HorizontalAlignment { get; set; }
        ExcelVAlign VerticalAlignment { get; set; }
        string NumberFormat { get; set; }
        void SetColor(Color color);
    }

    public interface IStyles : IReadOnlyList<IStyle>
    {
        IStyle this[string name] { get; }
        IStyle Add(string name);
        bool Contains(string name);
    }

    internal sealed class ListoraStyles : IStyles
    {
        private readonly ListoraWorkbook book;
        private readonly List<IStyle> styles;
        internal ListoraStyles(ListoraWorkbook book)
        {
            this.book = book;
            styles = book.ReadNamedStyles().Select(item => (IStyle)new ListoraCellStyle(book, item.Name, item.BuiltIn)).ToList();
        }
        public int Count => styles.Count;
        public IStyle this[int index] => styles[index];
        public IStyle this[string name] => styles.Find(style => EqualName(style.Name, name)) ??
            throw new KeyNotFoundException("Не найден стиль «" + name + "».");
        public IStyle Add(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name.Length > 255)
                throw new ArgumentException("Укажите непустое имя стиля длиной до 255 символов.", nameof(name));
            if (Contains(name)) throw new ArgumentException("Стиль «" + name + "» уже существует.", nameof(name));
            book.Patch(new StylePatch { Property = "DefineNamedStyle", Value = name });
            var style = new ListoraCellStyle(book, name, false);
            styles.Add(style);
            return style;
        }
        public bool Contains(string name) => styles.Exists(style => EqualName(style.Name, name));
        public IEnumerator<IStyle> GetEnumerator() => styles.GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
        private static bool EqualName(string a, string b) => string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }

    public sealed partial class ListoraWorkbook
    {
        private ListoraStyles namedStyles;
        public IStyles Styles => namedStyles ??= new ListoraStyles(this);
        internal (string Name, bool BuiltIn)[] ReadNamedStyles() =>
            PackageStyles.NamedStyles(SnapshotForStyles());
        internal StyleInfo ReadNamedStyle(string name) => PackageStyles.ReadNamed(SnapshotForStyles(), name);
        internal string ReadNamedStyleFormat(string name) => PackageStyles.ReadNamedNumberFormat(SnapshotForStyles(), name);
        internal void ChangeNamedStyle(string name, string property, object value) => Patch(new StylePatch
        {
            Property = "ChangeNamedStyle",
            Value = (name, property, value)
        });
        private string SnapshotForStyles()
        {
            EnsureStyleFile();
            FlushStyles();
            книга.SaveAs(рабочийПуть);
            return рабочийПуть;
        }
    }

    public sealed partial class ListoraRange
    {
        private ListoraCellStyle cellStyle;
        public IStyle CellStyle
        {
            get => cellStyle ??= new ListoraCellStyle(this);
            set
            {
                if (value == null) throw new ArgumentNullException(nameof(value));
                if (!(value is ListoraCellStyle style) || !ReferenceEquals(style.Owner, OwnerBook))
                    throw new ArgumentException("Укажите стиль или ячейку из текущей книги.", nameof(value));
                if (ReferenceEquals(style.SourceRange, this)) return;
                if (style.SourceRange == null) Patch("NamedStyle", style.Name);
                else
                {
                    var source = style.SourceRange;
                    Patch("CopyCellStyle", (source.worksheet.Name, source.Row, source.Column));
                }
            }
        }
    }

    internal static partial class PackageStyles
    {
        internal static (string Name, bool BuiltIn)[] NamedStyles(string path) => InspectStyles(path, styles => styles.StyleNames());
        internal static StyleInfo ReadNamed(string path, string name) => InspectStyles(path, styles => styles.Read(styles.NamedStyleId(name)));
        internal static string ReadNamedNumberFormat(string path, string name) => InspectStyles(path, styles => styles.NamedNumberFormat(name));

        private static T InspectStyles<T>(string path, Func<StyleTable, T> read)
        {
            using var stream = System.IO.File.OpenRead(path);
            using var zip = new System.IO.Compression.ZipArchive(stream, System.IO.Compression.ZipArchiveMode.Read);
            return read(new Package(zip).Styles);
        }

        internal sealed partial class Package
        {
            internal bool ApplyCompatibilityPatch(StylePatch patch)
            {
                switch (patch.Property)
                {
                    case "SortRange":
                        SortRange(patch);
                        return true;
                    case "DefineNamedStyle":
                        Styles.DefineNamedStyle((string)patch.Value);
                        return true;
                    case "ChangeNamedStyle":
                        var change = ((string Name, string Property, object Value))patch.Value;
                        Styles.ChangeNamedStyle(change.Name, change.Property, change.Value);
                        return true;
                    case "NamedStyle":
                        GetSheet(patch.Sheet).ApplyStyleId(patch, Styles.NamedStyleId((string)patch.Value));
                        return true;
                    case "CopyCellStyle":
                        var source = ((string Sheet, int Row, int Column))patch.Value;
                        GetSheet(patch.Sheet).ApplyStyleId(patch, GetSheet(source.Sheet).StyleAt(source.Row, source.Column));
                        return true;
                    default:
                        return false;
                }
            }
        }

        internal sealed partial class Sheet
        {
            internal void ApplyStyleId(StylePatch patch, int style)
            {
                for (int row = patch.Top; row <= patch.Bottom; row++)
                    for (int col = patch.Left; col <= patch.Right; col++)
                        SetStyleIfDifferent(row, col, style);
            }
        }

        internal sealed partial class StyleTable
        {
            private XElement NamedElements => Document.Root.Element(ns + "cellStyles");
            internal (string Name, bool BuiltIn)[] StyleNames() =>
                NamedElements?.Elements(ns + "cellStyle").Select(style => ((string)style.Attribute("name"), style.Attribute("builtinId") != null)).ToArray()
                ?? Array.Empty<(string, bool)>();

            private XElement FindNamedStyle(string name) => NamedElements?.Elements(ns + "cellStyle").FirstOrDefault(style =>
                string.Equals((string)style.Attribute("name"), name, StringComparison.OrdinalIgnoreCase));

            internal void DefineNamedStyle(string name)
            {
                if (FindNamedStyle(name) != null) throw new ArgumentException("Стиль «" + name + "» уже существует.", nameof(name));
                var bases = Document.Root.Element(ns + "cellStyleXfs");
                if (bases == null)
                {
                    bases = new XElement(ns + "cellStyleXfs");
                    xfs.AddBeforeSelf(bases);
                }
                var normal = FindNamedStyle("Normal");
                var source = normal == null ? Base(Xf(0)) ?? Xf(0) : Item(styleXfList, Int(normal.Attribute("xfId")));
                var newBase = new XElement(source);
                newBase.Attribute("xfId")?.Remove();
                int index = styleXfList.Count;
                bases.Add(newBase);
                styleXfList.Add(newBase);
                bases.SetAttributeValue("count", styleXfList.Count);

                var named = NamedElements;
                if (named == null)
                {
                    named = new XElement(ns + "cellStyles");
                    xfs.AddAfterSelf(named);
                }
                named.Add(new XElement(ns + "cellStyle", new XAttribute("name", name), new XAttribute("xfId", index)));
                named.SetAttributeValue("count", named.Elements(ns + "cellStyle").Count());
            }

            internal int NamedStyleId(string name)
            {
                var named = FindNamedStyle(name) ?? throw new KeyNotFoundException("Не найден стиль «" + name + "».");
                int baseId = Int(named.Attribute("xfId"));
                var cellFormat = new XElement(Item(styleXfList, baseId));
                cellFormat.SetAttributeValue("xfId", baseId);
                return Add(xfs, xfList, xfIds, cellFormat);
            }

            internal void ChangeNamedStyle(string name, string property, object value)
            {
                int oldId = NamedStyleId(name);
                XElement original = Xf(oldId);
                int baseId = Int(original.Attribute("xfId"));
                int count = xfList.Count;
                XElement changed = ChangeNamedComponent(oldId, property, value);
                if (XNode.DeepEquals(original, changed)) return;
                var inherited = new List<(int Id, XElement Format)>();
                // БАРС добавляет служебные apply* при записи. Сравниваем исходный
                // компонент по смыслу, а не все атрибуты записи cellXf.
                for (int i = 0; i < count; i++)
                {
                    XElement candidate = Xf(i);
                    if (Int(candidate.Attribute("xfId")) == baseId &&
                        SameNamedComponent(original, candidate, property))
                        inherited.Add((i, i == oldId ? changed : ChangeNamedComponent(i, property, value)));
                }
                var updatedBase = new XElement(changed);
                updatedBase.Attribute("xfId")?.Remove();
                styleXfList[baseId].ReplaceWith(updatedBase);
                styleXfList[baseId] = updatedBase;
                foreach (var item in inherited)
                {
                    Xf(item.Id).ReplaceWith(item.Format);
                    xfList[item.Id] = item.Format;
                }
                xfIds.Clear();
                for (int i = 0; i < xfList.Count; i++)
                {
                    string key = Key(xfList[i]);
                    if (!xfIds.ContainsKey(key)) xfIds.Add(key, i);
                }
                transitions.Clear();
            }

            private XElement ChangeNamedComponent(int id, string property, object value)
            {
                if (property != "NumberFormat") return new XElement(Xf(Change(id, property, value)));
                var format = new XElement(Xf(id));
                format.SetAttributeValue("numFmtId", NumberFormatId((string)value));
                format.SetAttributeValue("applyNumberFormat", "1");
                return format;
            }

            private bool SameNamedComponent(XElement basis, XElement candidate, string property)
            {
                string id = property == "NumberFormat" ? "numFmtId" :
                    property.StartsWith("Background", StringComparison.Ordinal) ? "fillId" :
                    property.StartsWith("Border", StringComparison.Ordinal) ? "borderId" :
                    property == "Locked" || property == "Wrap" || property == "Horizontal" || property == "Vertical" ? null : "fontId";
                if (id != null) return EffectiveId(basis, id) == EffectiveId(candidate, id);
                string part = property == "Locked" ? "protection" : "alignment";
                return XNode.DeepEquals(Part(basis, part), Part(candidate, part));
            }

            private static readonly Dictionary<int, string> BuiltInFormats = new Dictionary<int, string>
            {
                [0] = "General", [1] = "0", [2] = "0.00", [3] = "#,##0", [4] = "#,##0.00",
                [9] = "0%", [10] = "0.00%", [11] = "0.00E+00", [12] = "# ?/?", [13] = "# ??/??",
                [14] = "mm-dd-yy", [15] = "d-mmm-yy", [16] = "d-mmm", [17] = "mmm-yy", [18] = "h:mm AM/PM",
                [19] = "h:mm:ss AM/PM", [20] = "h:mm", [21] = "h:mm:ss", [22] = "m/d/yy h:mm", [49] = "@"
            };

            private int NumberFormatId(string format)
            {
                if (string.IsNullOrEmpty(format)) return 0;
                foreach (var builtIn in BuiltInFormats)
                    if (builtIn.Value == format) return builtIn.Key;
                var formats = Document.Root.Element(ns + "numFmts");
                if (formats == null)
                {
                    formats = new XElement(ns + "numFmts");
                    Document.Root.AddFirst(formats);
                }
                int id = 164;
                foreach (var number in formats.Elements(ns + "numFmt"))
                {
                    int existing = Int(number.Attribute("numFmtId"));
                    if ((string)number.Attribute("formatCode") == format) return existing;
                    id = Math.Max(id, existing + 1);
                }
                formats.Add(new XElement(ns + "numFmt", new XAttribute("numFmtId", id), new XAttribute("formatCode", format)));
                formats.SetAttributeValue("count", formats.Elements(ns + "numFmt").Count());
                return id;
            }

            internal string NamedNumberFormat(string name)
            {
                int id = EffectiveId(Xf(NamedStyleId(name)), "numFmtId");
                if (BuiltInFormats.TryGetValue(id, out string format)) return format;
                var custom = Document.Root.Element(ns + "numFmts")?.Elements(ns + "numFmt").FirstOrDefault(item => Int(item.Attribute("numFmtId")) == id);
                return (string)custom?.Attribute("formatCode") ?? throw new NotSupportedException("Неизвестный числовой формат: " + id);
            }
        }
    }
}

namespace Listora.Spreadsheets
{
    internal static partial class PackageStyles
    {
        internal sealed class XmlBook : IDisposable
        {
            private byte[] contents;
            private ZipArchive archive;
            private Package package;
            private string path;
            internal Sheet ActiveSheet => GetByName(package.ActiveName);
            internal int WorksheetsCount() => package.Descriptors.Count();
            internal string SheetName(int index) => (string)package.Descriptors.ElementAt(index).Attribute("name");
            internal Sheet GetByName(string name) => package.Descriptors.Any(s =>
                string.Equals((string)s.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) ? package.GetSheet(name) : null;
            internal void Open(string file)
            {
                byte[] input = File.ReadAllBytes(file);
                var next = new ZipArchive(new MemoryStream(input), ZipArchiveMode.Read);
                try
                {
                    var opened = new Package(next);
                    archive?.Dispose();
                    archive = next;
                    package = opened;
                    contents = input;
                    path = file;
                }
                catch { next.Dispose(); throw; }
            }

            internal void Create(string file)
            {
                using (var zip = new ZipArchive(File.Create(file), ZipArchiveMode.Create))
                {
                    Write(zip, "[Content_Types].xml", XDocument.Parse(
                        "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
                        "<Default Extension='rels' ContentType='application/vnd.openxmlformats-package.relationships+xml'/>" +
                        "<Default Extension='xml' ContentType='application/xml'/>" +
                        "<Override PartName='/xl/workbook.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'/>" +
                        "<Override PartName='/xl/worksheets/sheet1.xml' ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml'/></Types>"));
                    Write(zip, "_rels/.rels", XDocument.Parse("<Relationships xmlns='" + RelNs +
                        "'><Relationship Id='rId1' Type='" + OfficeRelNs + "/officeDocument' Target='xl/workbook.xml'/></Relationships>"));
                    Write(zip, "xl/_rels/workbook.xml.rels", XDocument.Parse("<Relationships xmlns='" + RelNs +
                        "'><Relationship Id='rId1' Type='" + OfficeRelNs + "/worksheet' Target='worksheets/sheet1.xml'/></Relationships>"));
                    Write(zip, "xl/workbook.xml", XDocument.Parse("<workbook xmlns='" + MainNs + "' xmlns:r='" + OfficeRelNs +
                        "'><bookViews><workbookView/></bookViews><sheets><sheet name='Sheet1' sheetId='1' r:id='rId1'/></sheets></workbook>"));
                    Write(zip, "xl/worksheets/sheet1.xml", EmptySheet());
                }
                Open(file);
            }

            internal void Save() => SaveAs(path, repairUnopenedSheets: true);
            internal void SaveAs(string file, bool repairUnopenedSheets = false)
            {
                string stage = file + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    File.WriteAllBytes(stage, contents);
                    using (var stream = File.Open(stage, FileMode.Open, FileAccess.ReadWrite))
                    using (var zip = new ZipArchive(stream, ZipArchiveMode.Update))
                    {
                        package.Save(zip, repairUnopenedSheets);
                        package.SaveStructure(zip);
                    }
                    File.Move(stage, file, true);
                }
                finally { if (File.Exists(stage)) File.Delete(stage); }
            }

            internal void SetActiveSheet(int index) => SetActiveSheet(SheetName(index));
            internal void SetActiveSheet(string name) => package.SetActive(name);
            internal void CreateNewSheet(string name) => package.AddSheet(name, EmptySheet());
            internal void RenameSheet(int index, string name) => package.RenameSheet(SheetName(index), name);
            internal void RemoveSheet(string name) => package.RemoveSheet(name);
            internal Sheet CopySheet(string source, string name) => CopySheet(this, source, name);
            internal Sheet CopySheet(XmlBook source, string sheet, string name) =>
                package.CloneSheet(source.package, sheet, name);
            internal void Protect(string password) => package.Protect(password);
            public void Dispose() => archive?.Dispose();
        }

        private static XDocument EmptySheet() => XDocument.Parse("<worksheet xmlns='" + MainNs +
            "'><sheetViews><sheetView workbookViewId='0'/></sheetViews><sheetData/></worksheet>");
        private static string QuoteSheet(string name) => "'" + name.Replace("'", "''") + "'";

        internal sealed partial class Package
        {
            private readonly HashSet<string> newSheetParts = new HashSet<string>();
            private readonly HashSet<string> removedParts = new HashSet<string>();
            private readonly Dictionary<string, byte[]> extraParts = new Dictionary<string, byte[]>();
            private string[] strings;
            private XNamespace Namespace => workbook.Root.Name.Namespace;
            internal IEnumerable<XElement> Descriptors => workbook.Root.Element(Namespace + "sheets").Elements(Namespace + "sheet");
            internal bool Date1904 => Bool((string)workbook.Root.Element(Namespace + "workbookPr")?.Attribute("date1904"));
            internal string ActiveName
            {
                get
                {
                    var view = workbook.Root.Element(Namespace + "bookViews")?.Element(Namespace + "workbookView");
                    int index = Int(view?.Attribute("activeTab"));
                    return (string)(Descriptors.ElementAtOrDefault(index) ?? Descriptors.First()).Attribute("name");
                }
            }
            internal int IndexOf(string name)
            {
                int index = 0;
                foreach (var sheet in Descriptors)
                {
                    if (string.Equals((string)sheet.Attribute("name"), name, StringComparison.OrdinalIgnoreCase)) return index;
                    index++;
                }
                return -1;
            }
            internal void SetActive(string name)
            {
                int index = IndexOf(name);
                if (index < 0) throw new ArgumentException("Не найден лист: " + name, nameof(name));
                EnsureWorkbookView().SetAttributeValue("activeTab", index);
                changedWorkbook = true;
            }
            private XElement EnsureWorkbookView()
            {
                var views = workbook.Root.Element(Namespace + "bookViews");
                if (views == null)
                {
                    views = new XElement(Namespace + "bookViews");
                    workbook.Root.Element(Namespace + "sheets").AddBeforeSelf(views);
                }
                var view = views.Element(Namespace + "workbookView");
                if (view == null)
                {
                    view = new XElement(Namespace + "workbookView");
                    views.Add(view);
                    changedWorkbook = true;
                }
                return view;
            }
            private bool RepairSheetViews(XDocument document)
            {
                var ns = document.Root.Name.Namespace;
                var views = document.Root.Element(ns + "sheetViews")?.Elements(ns + "sheetView");
                if (views == null || !views.Any()) return false;
                EnsureWorkbookView();
                bool changed = false;
                foreach (var view in views.Where(item => item.Attribute("workbookViewId") == null))
                {
                    view.SetAttributeValue("workbookViewId", 0);
                    changed = true;
                }
                return changed;
            }
            private void RepairUnopenedSheetViews(ZipArchive output)
            {
                var saved = new HashSet<string>(sheets.Values.Select(sheet => sheet.Path), StringComparer.Ordinal);
                foreach (var rel in relationships.Root.Elements())
                {
                    if (!((string)rel.Attribute("Type") ?? "").EndsWith("/worksheet", StringComparison.Ordinal) ||
                        (string)rel.Attribute("TargetMode") == "External") continue;
                    string part = ResolvePart(workbookPath, (string)rel.Attribute("Target"));
                    if (saved.Contains(part)) continue;
                    var document = Load(output, part);
                    if (document != null && RepairSheetViews(document))
                        Write(output, part, document);
                }
            }
            internal string SharedString(int index)
            {
                if (strings == null)
                {
                    var link = relationships.Root.Elements().FirstOrDefault(x => ((string)x.Attribute("Type") ?? "").EndsWith("/sharedStrings", StringComparison.Ordinal));
                    var xml = link == null ? null : Load(zip, ResolvePart(workbookPath, (string)link.Attribute("Target")));
                    strings = xml?.Root.Elements().Select(x => string.Concat(x.Descendants(x.Name.Namespace + "t").Select(t => t.Value))).ToArray() ?? Array.Empty<string>();
                }
                return strings[index];
            }

            private static string RelationshipsPart(string part)
            {
                int slash = part.LastIndexOf('/');
                return part.Substring(0, slash + 1) + "_rels/" + part.Substring(slash + 1) + ".rels";
            }
            private void ValidateName(string name, int except = -1)
            {
                if (string.IsNullOrWhiteSpace(name) || name.Length > 31 || name.IndexOfAny(new[] { ':', '\\', '/', '?', '*', '[', ']' }) >= 0)
                    throw new ArgumentException("Недопустимое имя листа: " + name, nameof(name));
                int found = IndexOf(name);
                if (found >= 0 && found != except) throw new ArgumentException("Лист уже существует: " + name, nameof(name));
            }
            internal Sheet AddSheet(string name, XDocument document)
            {
                ValidateName(name);
                string dir = workbookPath.Substring(0, workbookPath.LastIndexOf('/') + 1);
                int id = Descriptors.Select(x => Int(x.Attribute("sheetId"))).DefaultIfEmpty().Max() + 1;
                int number = id;
                string part;
                do { part = dir + "worksheets/sheet" + (number++).ToString(Invariant) + ".xml"; }
                while (zip.GetEntry(part) != null || newSheetParts.Contains(part) || removedParts.Contains(part));
                int relNumber = 1;
                string rel;
                do { rel = "rId" + (relNumber++).ToString(Invariant); } while (FindRel(rel) != null);
                relationships.Root.Add(new XElement(XName.Get("Relationship", RelNs), new XAttribute("Id", rel),
                    new XAttribute("Type", OfficeRelNs + "/worksheet"), new XAttribute("Target", "/" + part)));
                workbook.Root.Element(Namespace + "sheets").Add(new XElement(Namespace + "sheet",
                    new XAttribute("name", name), new XAttribute("sheetId", id), new XAttribute(XName.Get("id", OfficeRelNs), rel)));
                var sheet = new Sheet(part, document);
                sheet.Attach(this, name);
                sheets.Add(name, sheet);
                newSheetParts.Add(part);
                changedWorkbook = true;
                return sheet;
            }
            internal void RenameSheet(string oldName, string name)
            {
                int index = IndexOf(oldName);
                ValidateName(name, index);
                var sheet = GetSheet(oldName);
                RewriteReferences(oldName, (owner, text) => StructuralReferences.Rename(text, oldName, name));
                Descriptors.ElementAt(index).SetAttributeValue("name", name);
                sheets.Remove(oldName);
                sheet.Attach(this, name);
                sheets.Add(name, sheet);
                changedWorkbook = true;
            }
            internal void RemoveSheet(string name)
            {
                if (Descriptors.Count() <= 1) throw new InvalidOperationException("В книге должен остаться хотя бы один лист.");
                int index = IndexOf(name);
                var descriptor = Descriptors.ElementAt(index);
                string active = ActiveName;
                var sheet = GetSheet(name);
                var rel = FindRel((string)descriptor.Attribute(XName.Get("id", OfficeRelNs)));
                descriptor.Remove();
                rel?.Remove();
                sheets.Remove(name);
                newSheetParts.Remove(sheet.Path);
                removedParts.Add(sheet.Path);
                removedParts.Add(RelationshipsPart(sheet.Path));
                foreach (var item in workbook.Root.Element(Namespace + "definedNames")?.Elements().ToArray() ?? Array.Empty<XElement>())
                {
                    int local = Int(item.Attribute("localSheetId"), -1);
                    if (local == index) item.Remove();
                    else if (local > index) item.SetAttributeValue("localSheetId", local - 1);
                }
                RewriteReferences(name, (owner, text) => StructuralReferences.Rename(text, name, null));
                SetActive(IndexOf(active) < 0 ? (string)Descriptors.First().Attribute("name") : active);
            }

            internal Sheet CloneSheet(Package source, string name, string newName)
            {
                var original = source.GetSheet(name);
                var document = new XDocument(original.Document);
                bool sameBook = ReferenceEquals(this, source);
                string relPath = RelationshipsPart(original.Path);
                byte[] relations = source.extraParts.TryGetValue(relPath, out var saved) ? saved : null;
                if (relations == null && source.zip.GetEntry(relPath) is ZipArchiveEntry entry)
                {
                    using var data = new MemoryStream();
                    using (var input = entry.Open()) input.CopyTo(data);
                    relations = data.ToArray();
                }
                if (!sameBook && relations != null)
                    throw new NotSupportedException("Межкнижное копирование листа со связанными частями требует их переноса.");
                if (!sameBook)
                {
                    var imported = new Dictionary<int, int>();
                    foreach (var element in document.Descendants(Namespace + "c"))
                    {
                        if ((string)element.Attribute("t") == "s")
                        {
                            string value = source.SharedString(IntValue(element.Element(Namespace + "v")?.Value));
                            element.Element(Namespace + "v").Remove();
                            element.SetAttributeValue("t", "inlineStr");
                            element.Add(new XElement(Namespace + "is", TextNode(Namespace, value)));
                        }
                    }
                    foreach (var item in document.Descendants().Where(e => e.Name == Namespace + "c" || e.Name == Namespace + "row" || e.Name == Namespace + "col"))
                    {
                        string key = item.Name.LocalName == "col" ? "style" : "s";
                        if (item.Attribute(key) == null && item.Name.LocalName != "c") continue;
                        int style = Int(item.Attribute(key));
                        if (!imported.TryGetValue(style, out int replacement))
                            imported.Add(style, replacement = Styles.Import(source.Styles, style));
                        item.SetAttributeValue(key, replacement);
                    }
                }
                var result = AddSheet(newName, document);
                if (relations != null) extraParts.Add(RelationshipsPart(result.Path), relations);
                var names = workbook.Root.Element(Namespace + "definedNames");
                int sourceIndex = source.IndexOf(name);
                foreach (var item in source.workbook.Root.Element(source.Namespace + "definedNames")?.Elements()
                    .Where(e => Int(e.Attribute("localSheetId"), -1) == sourceIndex).ToArray() ?? Array.Empty<XElement>())
                {
                    var copy = new XElement(item);
                    copy.SetAttributeValue("localSheetId", IndexOf(newName));
                    copy.Value = StructuralReferences.Rename(copy.Value, name, newName);
                    if (names == null) names = AddDefinedNames();
                    names.Add(copy);
                }
                RequestCalculation();
                return result;
            }
            private XElement AddDefinedNames()
            {
                var names = new XElement(Namespace + "definedNames");
                var next = workbook.Root.Elements().FirstOrDefault(e => e.Name.LocalName == "calcPr" ||
                    e.Name.LocalName == "pivotCaches" || e.Name.LocalName == "extLst");
                if (next == null) workbook.Root.Add(names); else next.AddBeforeSelf(names);
                return names;
            }
            internal void SetLocalName(string sheet, string name, string reference)
            {
                var names = workbook.Root.Element(Namespace + "definedNames") ?? AddDefinedNames();
                int index = IndexOf(sheet);
                names.Elements().Where(e => (string)e.Attribute("name") == name && Int(e.Attribute("localSheetId"), -1) == index).Remove();
                if (!string.IsNullOrEmpty(reference))
                    names.Add(new XElement(Namespace + "definedName", new XAttribute("name", name),
                        new XAttribute("localSheetId", index), QuoteSheet(sheet) + "!" + reference));
                changedWorkbook = true;
            }
            internal void Protect(string password)
            {
                var node = workbook.Root.Element(Namespace + "workbookProtection");
                if (node == null)
                {
                    node = new XElement(Namespace + "workbookProtection");
                    var next = workbook.Root.Element(Namespace + "bookViews") ?? workbook.Root.Element(Namespace + "sheets");
                    next.AddBeforeSelf(node);
                }
                node.SetAttributeValue("lockStructure", "1");
                node.SetAttributeValue("workbookPassword", PasswordHash(password));
                changedWorkbook = true;
            }
            internal void RequestCalculation()
            {
                var calc = workbook.Root.Element(Namespace + "calcPr");
                if (calc == null)
                {
                    calc = new XElement(Namespace + "calcPr");
                    var anchor = workbook.Root.Element(Namespace + "definedNames") ?? workbook.Root.Element(Namespace + "sheets");
                    anchor.AddAfterSelf(calc);
                }
                calc.SetAttributeValue("calcMode", "auto");
                calc.SetAttributeValue("fullCalcOnLoad", "1");
                changedWorkbook = true;
                foreach (var rel in relationships.Root.Elements().Where(e => ((string)e.Attribute("Type") ?? "").EndsWith("/calcChain", StringComparison.Ordinal)).ToArray())
                {
                    removedParts.Add(ResolvePart(workbookPath, (string)rel.Attribute("Target")));
                    rel.Remove();
                }
            }
            internal void RewriteReferences(string sheet, Func<string, string, string> rewrite)
            {
                foreach (var descriptor in Descriptors)
                {
                    string owner = (string)descriptor.Attribute("name");
                    var tab = GetSheet(owner);
                    foreach (var formula in tab.Document.Descendants(Namespace + "f"))
                    {
                        string updated = rewrite(owner, formula.Value);
                        if (updated != formula.Value)
                        {
                            formula.Value = updated;
                            formula.Parent.Element(Namespace + "v")?.Remove();
                        }
                    }
                }
                foreach (var name in workbook.Root.Element(Namespace + "definedNames")?.Elements() ?? Enumerable.Empty<XElement>())
                {
                    int local = Int(name.Attribute("localSheetId"), -1);
                    name.Value = rewrite(local < 0 ? sheet : (string)Descriptors.ElementAt(local).Attribute("name"), name.Value);
                }
                RequestCalculation();
            }
            internal void SaveStructure(ZipArchive output)
            {
                foreach (string part in removedParts) output.GetEntry(part)?.Delete();
                foreach (var item in extraParts.Where(x => !removedParts.Contains(x.Key)))
                {
                    output.GetEntry(item.Key)?.Delete();
                    using var stream = output.CreateEntry(item.Key, CompressionLevel.Optimal).Open();
                    stream.Write(item.Value, 0, item.Value.Length);
                }
                if (newSheetParts.Count == 0 && removedParts.Count == 0) return;
                Write(output, relationsPath, relationships);
                // Read the content types from the output after the style part was added.
                var types = Load(output, "[Content_Types].xml");
                var ns = types.Root.Name.Namespace;
                types.Root.Elements(ns + "Override").Where(e => removedParts.Contains(((string)e.Attribute("PartName")).TrimStart('/'))).Remove();
                foreach (string part in newSheetParts)
                    types.Root.Add(new XElement(ns + "Override", new XAttribute("PartName", "/" + part),
                        new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")));
                Write(output, "[Content_Types].xml", types);
            }
        }

        private static int IntValue(string value) => int.Parse(value, Invariant);
        private static XElement TextNode(XNamespace ns, string value) =>
            new XElement(ns + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value);

        private static string PasswordHash(string password)
        {
            if (string.IsNullOrEmpty(password)) return null;
            int hash = 0;
            for (int i = password.Length - 1; i >= 0; i--)
            { hash = ((hash >> 14) & 1) | ((hash << 1) & 0x7fff); hash ^= password[i]; }
            hash = (((hash >> 14) & 1) | ((hash << 1) & 0x7fff)) ^ password.Length ^ 0xce4b;
            return hash.ToString("X4", Invariant);
        }
    }
}
namespace Listora.Spreadsheets
{
    internal static partial class PackageStyles
    {
        internal sealed partial class StyleTable
        {
            internal string Format(int style)
            {
                int id = EffectiveId(Xf(style), "numFmtId");
                if (BuiltInFormats.TryGetValue(id, out var known)) return known;
                return (string)Document.Root.Element(ns + "numFmts")?.Elements(ns + "numFmt")
                    .FirstOrDefault(x => Int(x.Attribute("numFmtId")) == id)?.Attribute("formatCode") ??
                    (id >= 14 && id <= 22 ? "m/d/yy" : "General");
            }
            private static void InsertFontProperty(XElement font, XElement property)
            {
                string[] order = { "b", "i", "strike", "outline", "shadow", "condense", "extend", "u",
                    "vertAlign", "sz", "color", "name", "family", "charset", "scheme" };
                int rank = Array.IndexOf(order, property.Name.LocalName);
                var next = font.Elements().FirstOrDefault(x => Array.IndexOf(order, x.Name.LocalName) > rank);
                if (next == null) font.Add(property); else next.AddBeforeSelf(property);
            }
            internal int WithFormat(int style, string format)
            {
                var xf = new XElement(Xf(style));
                xf.SetAttributeValue("numFmtId", NumberFormatId(format));
                xf.SetAttributeValue("applyNumberFormat", "1");
                return Add(xfs, xfList, xfIds, xf);
            }
            internal int Import(StyleTable from, int style)
            {
                var source = from.Xf(style);
                var xf = new XElement(source);
                xf.SetAttributeValue("xfId", 0);
                xf.SetAttributeValue("fontId", Add(fonts, fontList, fontIds, new XElement(from.Item(from.fontList, from.EffectiveId(source, "fontId")))));
                xf.SetAttributeValue("fillId", Add(fills, fillList, fillIds, new XElement(from.Item(from.fillList, from.EffectiveId(source, "fillId")))));
                xf.SetAttributeValue("borderId", Add(borders, borderList, borderIds, new XElement(from.Item(from.borderList, from.EffectiveId(source, "borderId")))));
                xf.SetAttributeValue("numFmtId", NumberFormatId(from.Format(style)));
                foreach (string key in new[] { "alignment", "protection" })
                    if (xf.Element(ns + key) == null && from.Part(source, key) is XElement part)
                        SetChild(xf, key, new XElement(part));
                return Add(xfs, xfList, xfIds, xf);
            }
        }

        internal sealed partial class Sheet
        {
            private Package owner;
            internal string Name { get; private set; }
            internal int Index => owner.IndexOf(Name);
            internal void Attach(Package package, string name) { owner = package; Name = name; }
            private XElement Existing(int row, int col) =>
                cells.TryGetValue(row, out var line) && line.TryGetValue(col, out var cell) ? cell : null;
            internal (int StartRow, int StartColumn, int EndRow, int EndColumn) GetSheetActiveRange()
            {
                int top = 0, left = ListoraWorksheetRange.MaxColumn, bottom = 0, right = 0;
                foreach (var line in cells)
                {
                    if (line.Value.Count == 0) continue;
                    if (top == 0 || line.Key < top) top = line.Key;
                    bottom = Math.Max(bottom, line.Key);
                    left = Math.Min(left, line.Value.First().Key);
                    right = Math.Max(right, line.Value.Last().Key);
                }
                if (bottom == 0) return (0, 0, 0, 0);
                foreach (var line in rows)
                    if (line.Value.Attribute("ht") != null || Bool((string)line.Value.Attribute("hidden")))
                        bottom = Math.Max(bottom, line.Key);
                return (top, left, bottom, right);
            }

            internal string GetAddress(int row, int col, int bottom, int right) =>
                row == bottom && col == right ? Address(row, col) : Address(row, col) + ":" + Address(bottom, right);
            internal string GetAddressGlobal(int row, int col, int bottom, int right) =>
                QuoteSheet(Name) + "!" + GetAddress(row, col, bottom, right);

            internal string GetFormat(int row, int col) => owner.Styles.Format(StyleAt(row, col));
            internal string GetFormula(int row, int col)
            {
                var formula = Existing(row, col)?.Element(ns + "f");
                if ((string)formula?.Attribute("t") != "shared" || !string.IsNullOrEmpty(formula.Value)) return formula?.Value;
                var si = (string)formula.Attribute("si");
                var master = data.Descendants(ns + "f").FirstOrDefault(f =>
                    (string)f.Attribute("t") == "shared" && (string)f.Attribute("si") == si && f.Value.Length != 0);
                if (master == null) throw new InvalidDataException("Не найдена основная ячейка общей формулы.");
                var p = CopyCoordinates((string)master.Parent.Attribute("r"));
                return SortFormula.Shift(master.Value, row - p.Row, col - p.Column);
            }
            internal bool HasFormula(int row, int col) => Existing(row, col)?.Element(ns + "f") != null;
            internal void ClearFormula(int row, int col)
            {
                if (!HasFormula(row, col)) return;
                ExpandShared();
                var cell = Existing(row, col);
                cell.Element(ns + "f").Remove();
                owner.RequestCalculation();
            }
            internal void ExpandShared()
            {
                var shared = data.Descendants(ns + "f").Where(f => (string)f.Attribute("t") == "shared").ToArray();
                if (shared.Length == 0) return;
                var resolved = shared.Select(f =>
                {
                    var address = CopyCoordinates((string)f.Parent.Attribute("r"));
                    return GetFormula(address.Row, address.Column);
                }).ToArray();
                for (int i = 0; i < shared.Length; i++)
                {
                    shared[i].RemoveAttributes();
                    shared[i].Value = resolved[i];
                }
            }
            internal void SetFormula(int row, int col, string formula, object calculatedValue = null)
            {
                ExpandShared();
                var cell = Cell(row, col);
                ClearContent(cell);
                cell.AddFirst(new XElement(ns + "f", formula.TrimStart('=')));
                if (calculatedValue != null)
                {
                    string cached;
                    switch (calculatedValue)
                    {
                        case bool logical:
                            cell.SetAttributeValue("t", "b");
                            cached = logical ? "1" : "0";
                            break;
                        case string text:
                            cell.SetAttributeValue("t", "str");
                            cached = text;
                            break;
                        case DateTime date:
                            cached = ToExcelDate(date).ToString("R", Invariant);
                            break;
                        default:
                            double number = Convert.ToDouble(calculatedValue, Invariant);
                            if (double.IsNaN(number) || double.IsInfinity(number))
                            {
                                cell.SetAttributeValue("t", "e");
                                cached = "#NUM!";
                            }
                            else cached = number.ToString("R", Invariant);
                            break;
                    }
                    cell.Element(ns + "f").AddAfterSelf(new XElement(ns + "v", cached));
                }
                owner.RequestCalculation();
            }
            internal object GetValue(int row, int col)
            {
                var cell = Existing(row, col);
                if (cell == null) return null;
                string value = cell.Element(ns + "v")?.Value;
                switch ((string)cell.Attribute("t"))
                {
                    case "inlineStr":
                        return string.Concat(cell.Element(ns + "is")?.Descendants(ns + "t").Select(t => t.Value) ?? Enumerable.Empty<string>());
                    case "s": return value == null ? null : owner.SharedString(IntValue(value));
                    case "b": return value == null ? null : (object)(value == "1");
                    case "str": case "e": return value;
                    case "d": return DateTime.Parse(value, Invariant, DateTimeStyles.RoundtripKind);
                }
                if (!double.TryParse(value, NumberStyles.Float, Invariant, out double number)) return value;
                if (LooksLikeDate(GetFormat(row, col)))
                {
                    double serial = number + (owner.Date1904 ? 1462 : number > 0 && number < 60 ? 1 : 0);
                    if (serial > -657435 && serial < 2958466) return DateTime.FromOADate(serial);
                }
                return number;
            }
            private static bool LooksLikeDate(string format)
            {
                string tokens = Regex.Replace(format ?? "", @"""[^""]*""|\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]", "", RegexOptions.IgnoreCase);
                return tokens.ToLowerInvariant().IndexOfAny(new[] { 'y', 'm', 'd', 'h', 's' }) >= 0;
            }
            internal string GetText(int row, int col)
            {
                var value = GetValue(row, col);
                var culture = CultureInfo.CurrentCulture;
                if (value == null) return "";
                if (value is bool logical) return logical ? "TRUE" : "FALSE";
                string format = GetFormat(row, col);
                if (value is double number && format != "General" && format != "@")
                    try { return number.ToString(format, culture); } catch (FormatException) { }
                if (value is DateTime date)
                {
                    string dateFormat = Regex.Replace(format, "m", "M", RegexOptions.IgnoreCase);
                    try { return date.ToString(dateFormat, culture); } catch (FormatException) { }
                }
                return Convert.ToString(value, culture);
            }
            private void ClearContent(XElement cell)
            {
                cell.Attribute("t")?.Remove();
                cell.Elements().Where(e => e.Name == ns + "f" || e.Name == ns + "v" || e.Name == ns + "is").Remove();
            }
            private double ToExcelDate(DateTime date) =>
                date.ToOADate() - (owner.Date1904 ? 1462 : date >= new DateTime(1900, 1, 1) && date < new DateTime(1900, 3, 1) ? 1 : 0);
            internal void SetValue(int row, int col, object value)
            {
                if (value is string text && text.Length == 0) value = null;
                var cell = Existing(row, col);
                if (value == null && cell == null) return;
                cell = cell ?? Cell(row, col);
                ClearContent(cell);
                if (value is string s)
                {
                    cell.SetAttributeValue("t", "inlineStr");
                    cell.AddFirst(new XElement(ns + "is", TextNode(ns, s)));
                }
                else if (value is bool flag)
                {
                    cell.SetAttributeValue("t", "b");
                    cell.AddFirst(new XElement(ns + "v", flag ? "1" : "0"));
                }
                else if (value is DateTime date)
                {
                    double serial = ToExcelDate(date);
                    cell.AddFirst(new XElement(ns + "v", serial.ToString("R", Invariant)));
                }
                else if (value != null)
                {
                    double number = Convert.ToDouble(value, Invariant);
                    if (double.IsNaN(number) || double.IsInfinity(number))
                    {
                        cell.SetAttributeValue("t", "e");
                        cell.AddFirst(new XElement(ns + "v", "#NUM!"));
                    }
                    else cell.AddFirst(new XElement(ns + "v", number.ToString("R", Invariant)));
                }
                owner.RequestCalculation();
            }
            internal void UsingRange(int row, int col, int? bottom = null, int? right = null, Action<XmlRange> action = null) =>
                action?.Invoke(new XmlRange(this, row, col, bottom ?? row, right ?? col));

            internal double GetRowHeight(int row) => rows.TryGetValue(row, out var line) && (double?)line.Attribute("ht") is double h
                ? h : (double?)Document.Root.Element(ns + "sheetFormatPr")?.Attribute("defaultRowHeight") ?? 15;
            private const int WidthPrecision = 256;
            private const int DigitWidthPixels = 7;
            private const int ColumnPaddingPixels = 5;
            private const double DefaultColumnWidth = 8.43;
            private const int PaddingWidthTicks = ColumnPaddingPixels * WidthPrecision / DigitWidthPixels;
            private const int HalfPixelTicks = WidthPrecision / (2 * DigitWidthPixels);

            private double? StoredDefaultColumnWidth =>
                (double?)Document.Root.Element(ns + "sheetFormatPr")?.Attribute("defaultColWidth");

            private static double ToStoredColumnWidth(double width)
            {
                // Public widths use character units. OOXML includes five pixels of padding.
                double ticks = Math.Floor(width * WidthPrecision);
                double stored = ticks < WidthPrecision
                    ? Math.Floor(ticks * (DigitWidthPixels + ColumnPaddingPixels) / DigitWidthPixels)
                    : ticks + PaddingWidthTicks;
                return Math.Min(255, stored / WidthPrecision);
            }

            internal double GetColumnWidth(int col)
            {
                var column = ColumnRecord(col);
                if (Bool((string)column?.Attribute("hidden"))) return 0;
                double? stored = (double?)column?.Attribute("width") ?? StoredDefaultColumnWidth;
                if (!stored.HasValue) return DefaultColumnWidth;
                int paddedDigit = DigitWidthPixels + ColumnPaddingPixels;
                double pixels = Math.Floor((stored.Value + HalfPixelTicks / (double)WidthPrecision) * DigitWidthPixels);
                double width = pixels < paddedDigit ? pixels / paddedDigit : (pixels - ColumnPaddingPixels) / DigitWidthPixels;
                return Math.Floor(width * WidthPrecision) / WidthPrecision;
            }
            private XElement ColumnRecord(int col) => columns.FirstOrDefault(x => Int(x.Attribute("min")) <= col && Int(x.Attribute("max")) >= col);
            private XElement ColumnForEdit(int col)
            {
                var current = ColumnRecord(col);
                if (current != null && Int(current.Attribute("min")) == col && Int(current.Attribute("max")) == col) return current;
                var node = current == null ? new XElement(ns + "col") : new XElement(current);
                node.SetAttributeValue("min", col);
                node.SetAttributeValue("max", col);
                var parent = Document.Root.Element(ns + "cols");
                if (parent == null) { parent = new XElement(ns + "cols"); data.AddBeforeSelf(parent); }
                if (current == null)
                {
                    var next = columns.FirstOrDefault(x => Int(x.Attribute("min")) > col);
                    if (next == null) parent.Add(node); else next.AddBeforeSelf(node);
                }
                else
                {
                    if (Int(current.Attribute("min")) < col)
                    {
                        var before = new XElement(current);
                        before.SetAttributeValue("max", col - 1);
                        current.AddBeforeSelf(before);
                    }
                    current.AddBeforeSelf(node);
                    if (Int(current.Attribute("max")) > col)
                    {
                        var after = new XElement(current);
                        after.SetAttributeValue("min", col + 1);
                        current.AddBeforeSelf(after);
                    }
                    current.Remove();
                }
                columns.Clear();
                columns.AddRange(parent.Elements(ns + "col"));
                return node;
            }
            internal void SetRowHeight(int row, double height)
            {
                var line = GetOrCreateRow(row);
                line.SetAttributeValue("ht", height);
                line.SetAttributeValue("customHeight", "1");
            }
            internal void SetColumnWidth(int col, double width)
            {
                if (double.IsNaN(width) || width < 0) throw new ArgumentOutOfRangeException(nameof(width));
                var column = ColumnForEdit(col);
                if (width == 0)
                {
                    if (column.Attribute("width") == null)
                        column.SetAttributeValue("width", StoredDefaultColumnWidth ?? ToStoredColumnWidth(DefaultColumnWidth));
                    column.SetAttributeValue("hidden", "1");
                }
                else
                {
                    column.SetAttributeValue("width", ToStoredColumnWidth(Math.Min(width, 255)));
                    column.Attribute("hidden")?.Remove();
                }
                column.SetAttributeValue("customWidth", "1");
            }
            internal void HideRow(int row) => GetOrCreateRow(row).SetAttributeValue("hidden", "1");
            internal void HideColumn(int col) => ColumnForEdit(col).SetAttributeValue("hidden", "1");
            internal void SetDefaultStyle(bool byRow, int index, string property, object value)
            {
                var item = byRow ? GetOrCreateRow(index) : ColumnForEdit(index);
                string key = byRow ? "s" : "style";
                item.SetAttributeValue(key, owner.Styles.Change(Int(item.Attribute(key)), property, value));
                if (byRow) item.SetAttributeValue("customFormat", "1");
            }
            internal void Group(bool byRow, int first, int last, bool collapsed)
            {
                for (int i = first; i <= last; i++)
                {
                    var item = byRow ? GetOrCreateRow(i) : ColumnForEdit(i);
                    item.SetAttributeValue("outlineLevel", Math.Min(7, Int(item.Attribute("outlineLevel")) + 1));
                }
                int limit = byRow ? ListoraWorksheetRange.MaxRow : ListoraWorksheetRange.MaxColumn;
                if (collapsed && last < limit)
                {
                    var summary = byRow ? GetOrCreateRow(last + 1) : ColumnForEdit(last + 1);
                    summary.SetAttributeValue("collapsed", "1");
                }
            }
            internal void AutoFitColumn(int col)
            {
                int length = cells.Keys.Select(row => GetText(row, col).Split('\n').Max(x => x.Length)).DefaultIfEmpty().Max();
                SetColumnWidth(col, Math.Min(255, Math.Max(1, length + 2)));
            }
            internal void AutofitColumns()
            {
                var bounds = GetSheetActiveRange();
                for (int col = Math.Max(1, bounds.StartColumn); col <= bounds.EndColumn; col++) AutoFitColumn(col);
            }
            internal void SetAutoHeightToRow(int row)
            {
                if (!cells.TryGetValue(row, out var line) || line.Count == 0) return;
                double height = (double?)Document.Root.Element(ns + "sheetFormatPr")?.Attribute("defaultRowHeight") ?? 15;
                foreach (int col in line.Keys)
                {
                    string text = GetText(row, col);
                    if (text.Length == 0) continue;
                    var style = owner.Styles.Read(StyleAt(row, col));
                    double width = Math.Max(1, GetColumnWidth(col) * 11 / Math.Max(1, style.Size));
                    int lines = text.Split('\n').Sum(x => style.Wrap ? Math.Max(1, (int)Math.Ceiling(x.Length / width)) : 1);
                    height = Math.Max(height, lines * style.Size * 1.25);
                }
                SetRowHeight(row, Math.Min(height, 409));
            }
            internal void FreezePanes(int row, int col)
            {
                var views = Document.Root.Element(ns + "sheetViews");
                if (views == null)
                {
                    views = new XElement(ns + "sheetViews");
                    AddBeforeLater(views, new[] { "sheetFormatPr", "cols", "sheetData" });
                }
                var view = views.Element(ns + "sheetView");
                if (view == null) { view = new XElement(ns + "sheetView", new XAttribute("workbookViewId", 0)); views.Add(view); }
                view.Element(ns + "pane")?.Remove();
                if (row > 1 || col > 1)
                    view.AddFirst(new XElement(ns + "pane", new XAttribute("xSplit", col - 1),
                        new XAttribute("ySplit", row - 1), new XAttribute("topLeftCell", Address(row, col)),
                        new XAttribute("activePane", row > 1 && col > 1 ? "bottomRight" : row > 1 ? "bottomLeft" : "topRight"),
                        new XAttribute("state", "frozen")));
            }
            internal void Protect(string password)
            {
                var node = Document.Root.Element(ns + "sheetProtection");
                if (node == null)
                {
                    node = new XElement(ns + "sheetProtection");
                    var after = Document.Root.Element(ns + "sheetCalcPr") ?? data;
                    after.AddAfterSelf(node);
                }
                node.SetAttributeValue("sheet", "1");
                node.SetAttributeValue("password", PasswordHash(password));
            }
            internal void UnProtect(string password)
            {
                var node = Document.Root.Element(ns + "sheetProtection");
                string hash = (string)node?.Attribute("password");
                if (hash != null && !string.Equals(hash, PasswordHash(password), StringComparison.OrdinalIgnoreCase))
                    throw new ArgumentException("Неверный пароль листа.", nameof(password));
                if (node?.Attribute("hashValue") != null) throw new NotSupportedException("Этот способ защиты листа не поддерживается.");
                node?.Remove();
            }
            internal void SetOrientation(ExcelPageOrientation orientation)
            {
                var node = Document.Root.Element(ns + "pageSetup");
                if (node == null)
                {
                    node = new XElement(ns + "pageSetup");
                    AddBeforeLater(node, new[] { "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches",
                        "ignoredErrors", "drawing", "legacyDrawing", "tableParts", "extLst" });
                }
                node.SetAttributeValue("orientation", orientation == ExcelPageOrientation.Landscape ? "landscape" : "portrait");
            }
            internal void SetRepeatRowsAddress(string value)
            {
                if (!string.IsNullOrEmpty(value)) value = Regex.Replace(value, @"(?<!\$)\b[0-9]+", "$$$&");
                owner.SetLocalName(Name, "_xlnm.Print_Titles", value);
            }

            internal (int FirstRow, int FirstColumn, int LastRow, int LastColumn)? GetMergeAreaDimensions(int row, int col)
            {
                foreach (var element in Document.Root.Element(ns + "mergeCells")?.Elements() ?? Enumerable.Empty<XElement>())
                {
                    var area = ReadMerge(element);
                    if (area.Top <= row && area.Bottom >= row && area.Left <= col && area.Right >= col)
                        return (area.Top, area.Left, area.Bottom, area.Right);
                }
                return null;
            }
            internal void UnMerge(int top, int left, int bottom, int right)
            {
                var node = Document.Root.Element(ns + "mergeCells");
                if (node == null) return;
                node.Elements().Where(e =>
                {
                    var a = ReadMerge(e);
                    return a.Top <= bottom && a.Bottom >= top && a.Left <= right && a.Right >= left;
                }).Remove();
                UpdateMerges(node);
            }
            private static void UpdateMerges(XElement node)
            {
                if (node.HasElements) node.SetAttributeValue("count", node.Elements().Count());
                else node.Remove();
            }
            internal void Merge(int top, int left, int bottom, int right)
            {
                var node = Document.Root.Element(ns + "mergeCells");
                if (node == null)
                {
                    node = new XElement(ns + "mergeCells");
                    var before = new HashSet<string> { "sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
                        "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState",
                        "dataConsolidate", "customSheetViews" };
                    Document.Root.Elements().Last(x => before.Contains(x.Name.LocalName)).AddAfterSelf(node);
                }
                node.Add(new XElement(ns + "mergeCell", new XAttribute("ref", GetAddress(top, left, bottom, right))));
                UpdateMerges(node);
            }
        }

        internal sealed class XmlRange
        {
            private readonly Sheet sheet;
            private readonly int top, left, bottom, right;
            internal XmlRange(Sheet sheet, int top, int left, int bottom, int right)
            { this.sheet = sheet; this.top = top; this.left = left; this.bottom = bottom; this.right = right; }
            internal void SetNumberFormat(string format) => sheet.FormatRange(top, left, bottom, right, format);
            internal void Merge() => sheet.Merge(top, left, bottom, right);
            internal void UnmergeAllStartsFromCellsInRange() => sheet.UnMerge(top, left, bottom, right);
            internal void Clear() => sheet.ClearRange(top, left, bottom, right, true);
            internal void ClearFormulas() => sheet.ClearRange(top, left, bottom, right, false);
            internal void CopyTo(int row, int col) => sheet.CopyCells(top, left, bottom, right, row, col);
            internal void AutoFitColumns() { for (int col = left; col <= right; col++) sheet.AutoFitColumn(col); }
        }
    }
}
namespace Listora.Spreadsheets
{
    internal static class StructuralReferences
    {
        private const string SheetName = @"'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*";
        private const string Cell = @"\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}";
        private static readonly Regex References = new Regex(
            @"""(?:[^""]|"""")*""|\[[^\[\]]*\](?:" + SheetName + @"![^\s,+*/()]*)?|" +
            @"(?<![\w.!:\[\]])(?:(?<sheet>" + SheetName + @")!)?(?:" +
            "(?<a>" + Cell + ")(?::(?<b>" + Cell + "))?|" +
            @"(?<c>\$?[A-Za-z]{1,3}):(?<d>\$?[A-Za-z]{1,3})|(?<r>\$?[1-9][0-9]{0,6}):(?<s>\$?[1-9][0-9]{0,6}))" +
            @"(?![\w.!(\[])", RegexOptions.CultureInvariant);
        private static readonly Regex SheetReferences = new Regex(
            @"""(?:[^""]|"""")*""|\[[^\[\]]*\](?:" + SheetName + @"!)?|(?<![\w.!:\[\]])(?<sheet>" + SheetName + ")!",
            RegexOptions.CultureInvariant);

        private static bool EqualSheet(string token, string name) =>
            string.Equals(token.StartsWith("'") ? token.Substring(1, token.Length - 2).Replace("''", "'") : token,
                name, StringComparison.OrdinalIgnoreCase);
        internal static string Rename(string text, string oldName, string name) =>
            SheetReferences.Replace(text, match => match.Groups["sheet"].Success && EqualSheet(match.Groups["sheet"].Value, oldName)
                ? name == null ? "#REF!" : "'" + name.Replace("'", "''") + "'!"
                : match.Value);
        internal static int? Move(int n, int index, int count, bool insert)
        {
            if (n < index) return n;
            if (insert) return n + count;
            return n < index + count ? (int?)null : n - count;
        }
        internal static (int Start, int End)? Interval(int a, int b, int index, int count, bool insert)
        {
            if (insert) return (Move(a, index, count, true).Value, Move(b, index, count, true).Value);
            int end = index + count - 1;
            if (a >= index && b <= end) return null;
            return (a < index ? a : a > end ? a - count : index, b < index ? b : b > end ? b - count : index - 1);
        }
        private static int ColumnNumber(string text)
        {
            int result = 0;
            foreach (char c in text)
                if (c != '$') result = result * 26 + char.ToUpperInvariant(c) - 'A' + 1;
            return result;
        }
        private static string ColumnName(int n)
        {
            string text = "";
            while (n > 0) { n--; text = (char)('A' + n % 26) + text; n /= 26; }
            return text;
        }
        private static string MoveCell(string cell, int value, bool rows)
        {
            int i = 0;
            while (i < cell.Length && !char.IsDigit(cell[i])) i++;
            if (rows) return cell.Substring(0, i) + value.ToString(CultureInfo.InvariantCulture);
            return (cell.StartsWith("$") ? "$" : "") + ColumnName(value) + (cell[i - 1] == '$' ? "$" : "") + cell.Substring(i);
        }
        private static int Axis(string cell, bool rows) => rows ? SortFormula.Row(cell) :
            ColumnNumber(Regex.Match(cell, @"^\$?[A-Za-z]+").Value);
        internal static string Adjust(string text, string owner, string target, int index, int count, bool rows, bool insert)
        {
            return References.Replace(text, m =>
            {
                string sheet = m.Groups["sheet"].Value;
                if (!EqualSheet(sheet.Length == 0 ? owner : sheet, target)) return m.Value;
                string prefix = sheet.Length == 0 ? "" : sheet + "!";
                if (m.Groups["a"].Success)
                {
                    string a = m.Groups["a"].Value;
                    string b = m.Groups["b"].Success ? m.Groups["b"].Value : a;
                    if (Axis(a, false) > 16384 || Axis(b, false) > 16384 ||
                        Axis(a, true) > 1048576 || Axis(b, true) > 1048576) return m.Value;
                    int first = Axis(a, rows), last = Axis(b, rows);
                    var span = Interval(Math.Min(first, last), Math.Max(first, last), index, count, insert);
                    if (!span.HasValue || span.Value.End > (rows ? 1048576 : 16384)) return prefix + "#REF!";
                    string left = MoveCell(a, first <= last ? span.Value.Start : span.Value.End, rows);
                    return prefix + left + (m.Groups["b"].Success ? ":" + MoveCell(b, first <= last ? span.Value.End : span.Value.Start, rows) : "");
                }
                var head = m.Groups[rows ? "r" : "c"];
                if (!head.Success) return m.Value;
                var tail = m.Groups[rows ? "s" : "d"];
                int Parse(string value) => rows ? int.Parse(value.TrimStart('$'), CultureInfo.InvariantCulture) : ColumnNumber(value);
                string Format(string old, int number) => (old.StartsWith("$") ? "$" : "") +
                    (rows ? number.ToString(CultureInfo.InvariantCulture) : ColumnName(number));
                var whole = Interval(Parse(head.Value), Parse(tail.Value), index, count, insert);
                if (!whole.HasValue || whole.Value.End > (rows ? 1048576 : 16384)) return prefix + "#REF!";
                return prefix + Format(head.Value, whole.Value.Start) + ":" + Format(tail.Value, whole.Value.End);
            });
        }
    }

    internal static partial class PackageStyles
    {
        internal sealed partial class Sheet
        {
            internal void FormatRange(int top, int left, int bottom, int right, string format)
            {
                var ids = new Dictionary<int, int>();
                for (int row = top; row <= bottom; row++)
                    for (int col = left; col <= right; col++)
                    {
                        int previous = StyleAt(row, col);
                        if (!ids.TryGetValue(previous, out int next))
                            ids.Add(previous, next = owner.Styles.WithFormat(previous, format));
                        Cell(row, col).SetAttributeValue("s", next);
                    }
            }
            internal void ClearRange(int top, int left, int bottom, int right, bool all)
            {
                ExpandShared();
                foreach (var line in cells.Where(x => x.Key >= top && x.Key <= bottom))
                    foreach (var item in line.Value.Where(x => x.Key >= left && x.Key <= right).ToArray())
                    {
                        if (all)
                        {
                            item.Value.Remove();
                            line.Value.Remove(item.Key);
                        }
                        else if (item.Value.Element(ns + "f") != null)
                            ClearContent(item.Value);
                    }
                owner.RequestCalculation();
            }

            internal void CopyCells(int top, int left, int bottom, int right, int row, int col)
            {
                var source = new Sheet(Path, new XDocument(Document));
                source.Attach(owner, Name);
                source.ExpandShared();
                ExpandShared();
                CopyCellsAndMerges(source, this, top, left, bottom, right, row, col);
                Reindex();
                owner.RequestCalculation();
            }
            internal void InsertRow(int row, int count) => MoveStructure(row, count, true, true);
            internal void InsertColumn(int col, int count) => MoveStructure(col, count, false, true);
            internal void DeleteRows(int row, int count) => MoveStructure(row, count, true, false);
            internal void DeleteColumns(int col, int count) => MoveStructure(col, count, false, false);
            private void Reindex()
            {
                rows.Clear();
                cells.Clear();
                columns.Clear();
                foreach (var row in data.Elements(ns + "row"))
                {
                    int r = Int(row.Attribute("r"));
                    rows.Add(r, row);
                    var line = new SortedDictionary<int, XElement>();
                    foreach (var cell in row.Elements(ns + "c")) line.Add(Column((string)cell.Attribute("r")), cell);
                    cells.Add(r, line);
                }
                var cols = Document.Root.Element(ns + "cols");
                if (cols != null) columns.AddRange(cols.Elements(ns + "col"));
            }
            private void MoveStructure(int index, int count, bool byRow, bool insert)
            {
                int limit = byRow ? ListoraWorksheetRange.MaxRow : ListoraWorksheetRange.MaxColumn;
                if (index < 1 || index > limit || count < 1 || count > limit - index + 1)
                    throw new ArgumentOutOfRangeException(nameof(index));
                if (insert && (byRow ? rows.Keys.DefaultIfEmpty().Max() : cells.Values.SelectMany(x => x.Keys).DefaultIfEmpty().Max()) > limit - count)
                    throw new ArgumentException("Вставка сдвинет данные за пределы листа.");
                if (Document.Root.Elements().Any(x => x.Name == ns + "tableParts" || x.Name == ns + "drawing" || x.Name == ns + "legacyDrawing"))
                    throw new NotSupportedException("Сдвиг строк или столбцов листа с таблицами, рисунками либо примечаниями требует переноса их ссылок.");
                ExpandShared();
                string Adjust(string text) => StructuralReferences.Adjust(text, Name, Name, index, count, byRow, insert);
                owner.RewriteReferences(Name, (sheetName, text) =>
                    StructuralReferences.Adjust(text, sheetName, Name, index, count, byRow, insert));
                foreach (var line in rows)
                {
                    int? newRow = byRow ? StructuralReferences.Move(line.Key, index, count, insert) : line.Key;
                    if (!newRow.HasValue) { line.Value.Remove(); continue; }
                    line.Value.SetAttributeValue("r", newRow.Value);
                    line.Value.Attribute("spans")?.Remove();
                    foreach (var item in cells[line.Key])
                    {
                        int? newCol = byRow ? item.Key : StructuralReferences.Move(item.Key, index, count, insert);
                        if (!newCol.HasValue) item.Value.Remove();
                        else item.Value.SetAttributeValue("r", Address(newRow.Value, newCol.Value));
                    }
                }
                if (!byRow)
                {
                    foreach (var column in columns)
                    {
                        var span = StructuralReferences.Interval(Int(column.Attribute("min")), Int(column.Attribute("max")), index, count, insert);
                        if (!span.HasValue || span.Value.Start > limit) column.Remove();
                        else
                        {
                            column.SetAttributeValue("min", span.Value.Start);
                            column.SetAttributeValue("max", Math.Min(limit, span.Value.End));
                        }
                    }
                }
                foreach (var node in Document.Root.Descendants().ToArray())
                {
                    foreach (var attribute in node.Attributes().Where(a => a.Name.LocalName == "ref" || a.Name.LocalName == "sqref").ToArray())
                    {
                        if (node.Name == ns + "c" || node.Name == ns + "dimension") continue;
                        var refs = attribute.Value.Split(' ').Select(Adjust).Where(s => !s.Contains("#REF!")).ToArray();
                        if (refs.Length != 0) attribute.Value = string.Join(" ", refs);
                        else if (node.Name == ns + "f") attribute.Remove();
                        else if (node.Parent != null) node.Remove();
                    }
                    if (node.Name.LocalName == "formula" || node.Name.LocalName == "formula1" || node.Name.LocalName == "formula2")
                        node.Value = Adjust(node.Value);
                }
                var merged = Document.Root.Element(ns + "mergeCells");
                if (merged != null)
                {
                    merged.Elements().Where(e => !((string)e.Attribute("ref")).Contains(":")).Remove();
                    UpdateMerges(merged);
                }
                var validations = Document.Root.Element(ns + "dataValidations");
                if (validations != null) validations.SetAttributeValue("count", validations.Elements(ns + "dataValidation").Count());
                Reindex();
                UpdateDimension();
            }
            internal void UpdateDimension()
            {
                var bounds = GetSheetActiveRange();
                var node = Document.Root.Element(ns + "dimension");
                if (node == null)
                {
                    node = new XElement(ns + "dimension");
                    AddBeforeLater(node, new[] { "sheetViews", "sheetFormatPr", "cols", "sheetData" });
                }
                node.SetAttributeValue("ref", bounds.EndRow == 0 ? "A1" :
                    GetAddress(bounds.StartRow, bounds.StartColumn, bounds.EndRow, bounds.EndColumn));
            }
        }
    }
}

