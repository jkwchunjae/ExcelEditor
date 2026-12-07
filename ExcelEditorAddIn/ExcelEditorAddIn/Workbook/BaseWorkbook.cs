using EeCommon;
using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelEditorAddIn
{
    public class BaseWorkbook
    {
        public ElementType ElementType => Element.Type;
        public string FilePath { get; protected set; }
        public IElement Element { get; protected set; }
        public Excel.Workbook Workbook { get; protected set; }
        public BaseWorksheet MainWorksheet { get; protected set;  }

        protected Metadata Metadata { get; private set; }

        protected bool Dirty = false;
        private string _dataFingerprint;
        private string _metadataFingerprint;


        public event EventHandler<Excel.Workbook> WorkbookCreated;
        public event EventHandler<BaseWorkbook> Closed;

        public BaseWorkbook(IElement element, string filePath, string originalText = null)
        {
            FilePath = filePath;
            Element = element;
            _dataFingerprint = Fingerprint(originalText ?? File.ReadAllText(filePath));
        }

        public virtual void Open() { }

        protected Excel.Workbook MakeWorkbook()
        {
            Workbook = Globals.ThisAddIn.Application.Workbooks.Add();
            CreateWorkbookFile();

            WorkbookCreated?.Invoke(this, Workbook);

            return Workbook;
        }

        private void CreateWorkbookFile()
        {
            var workbookPath = PathOf.TemporaryFilePath(FilePath);
            if (!Directory.Exists(PathOf.LocalRootDirectory))
            {
                Directory.CreateDirectory(PathOf.LocalRootDirectory);
            }

            if (File.Exists(workbookPath))
            {
                try
                {
                    File.Delete(workbookPath);
                }
                catch
                {
                    MessageBox.Show("Opened another file.");
                    throw;
                }
            }

            Workbook.SaveAs(workbookPath);
        }

        protected Metadata OpenMetadata()
        {
            var metadataPath = Element.MetadataFilePath(FilePath);

            if (!File.Exists(metadataPath))
            {
                Metadata = new Metadata();
                return Metadata;
            }

            try
            {
                var metadataText = File.ReadAllText(metadataPath, Encoding.UTF8);
                _metadataFingerprint = Fingerprint(metadataText);
                Metadata = Element.Deserialize<Metadata>(metadataText) ?? new Metadata();
                return Metadata;
            }
            catch
            {
                Metadata = new Metadata();
                return Metadata;
            }
        }

        public void Save()
        {
            Workbook.Save();
        }

        public void AttachEvents()
        {
            Workbook.BeforeSave += Workbook_BeforeSave;
            Workbook.BeforeClose += Workbook_BeforeClose;
        }

        private void DetachEvents()
        {
            Workbook.BeforeSave -= Workbook_BeforeSave;
            Workbook.BeforeClose -= Workbook_BeforeClose;
        }

        private static string Fingerprint(string text)
        {
            using (var hash = SHA256.Create())
                return Convert.ToBase64String(hash.ComputeHash(Encoding.UTF8.GetBytes(text)));
        }

        private static void WriteFile(string path, string text, ref string expectedFingerprint)
        {
            var directory = Path.GetDirectoryName(Path.GetFullPath(path));
            var tempPath = Path.Combine(directory, Guid.NewGuid().ToString("N") + ".tmp");
            var nextFingerprint = Fingerprint(text);
            try
            {
                using (var stream = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                using (var writer = new StreamWriter(stream, new UTF8Encoding(false)))
                {
                    writer.Write(text);
                    writer.Flush();
                    stream.Flush(true);
                }

                using (var saveLock = new FileStream(path + ".exceleditor.lock", FileMode.CreateNew,
                    FileAccess.Write, FileShare.None, 1, FileOptions.DeleteOnClose))
                {
                    if (expectedFingerprint == null)
                    {
                        File.Move(tempPath, path);
                    }
                    else
                    {
                        using (var original = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete))
                        using (var reader = new StreamReader(original, Encoding.UTF8, true))
                        {
                            if (Fingerprint(reader.ReadToEnd()) != expectedFingerprint)
                                throw new IOException("열린 뒤 외부에서 변경된 파일입니다. 편집 내용을 다른 이름으로 저장할 수 있습니다.");
                            File.Replace(tempPath, path, null);
                        }
                    }
                }
                expectedFingerprint = nextFingerprint;
            }
            finally
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
            }
        }

        private bool TrySaveChanges()
        {
            var path = FilePath;
            bool dataSaved = false;
            try
            {
                if (Dirty)
                {
                    WriteFile(path, Element.GetSaveText(), ref _dataFingerprint);
                    Dirty = false;
                    dataSaved = true;
                }
                path = Element.MetadataFilePath(FilePath);
                MainWorksheet.UpdateMetadata();
                if (Metadata.Dirty)
                {
                    WriteFile(path, Element.Serialize(Metadata), ref _metadataFingerprint);
                    Metadata.Dirty = false;
                }
                return true;
            }
            catch (Exception ex)
            {
                var message = dataSaved ? "JSON은 저장했습니다. 열 설정을 저장하지 못했습니다." : "저장하지 못했습니다.";
                MessageBox.Show($"{message}\r\n{path}\r\n{ex.Message}", "Excel Editor");
                return false;
            }
        }

        private void Workbook_BeforeSave(bool SaveAsUI, ref bool Cancel)
        {
            if (Cancel)
                return;
            if (SaveAsUI)
            {
                Cancel = true;
                SaveJsonCopy();
                return;
            }
            if (!TrySaveChanges())
                Cancel = true;
        }

        public void SaveJsonCopy()
        {
            using (var dialog = new SaveFileDialog
            {
                Title = "JSON 사본 저장 (원본 계속 편집)",
                Filter = "JSON 파일 (*.json)|*.json",
                DefaultExt = "json",
                AddExtension = true,
                OverwritePrompt = true,
                RestoreDirectory = true,
                InitialDirectory = Path.GetDirectoryName(Path.GetFullPath(FilePath)),
                FileName = Path.GetFileNameWithoutExtension(FilePath) + " (사본).json",
            })
            {
                if (dialog.ShowDialog() != DialogResult.OK)
                    return;

                var path = Path.GetFullPath(dialog.FileName);
                if (!String.Equals(Path.GetExtension(path), ".json", StringComparison.OrdinalIgnoreCase) ||
                    String.Equals(path, Path.GetFullPath(FilePath), StringComparison.OrdinalIgnoreCase) ||
                    String.Equals(path, Path.GetFullPath(Element.MetadataFilePath(FilePath)), StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show("원본과 열 설정 파일 이외의 .json 경로를 선택해 주세요.", "Excel Editor");
                    return;
                }
                try
                {
                    var fingerprint = File.Exists(path) ? Fingerprint(File.ReadAllText(path)) : null;
                    WriteFile(path, Element.GetSaveText(), ref fingerprint);
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"JSON 사본을 저장하지 못했습니다.\r\n{path}\r\n{ex.Message}", "Excel Editor");
                }
            }
        }

        private void Workbook_BeforeClose(ref bool Cancel)
        {
            if (Cancel)
                return;
            try
            {
                MainWorksheet.UpdateMetadata();
                if (Dirty || Metadata.Dirty)
                {
                    var result = MessageBox.Show("저장하지 않은 변경내역이 있습니다.\r\n저장하시겠습니까?", "Excel Editor", MessageBoxButtons.YesNoCancel);
                    if (result == DialogResult.Cancel || (result == DialogResult.Yes && !TrySaveChanges()))
                    {
                        Cancel = true;
                        return;
                    }
                }
                // The XLSX is a private working copy. Avoid Excel's second save prompt.
                Workbook.Saved = true;
                DetachEvents();
                Closed?.Invoke(this, this);
            }
            catch (Exception ex)
            {
                Cancel = true;
                MessageBox.Show(ex.Message, "Excel Editor");
            }
        }
    }
}
