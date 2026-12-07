using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Tools.Excel;
using System.Windows.Forms;
using System.IO;
using EeJson;
using EeCommon;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace ExcelEditorAddIn
{
    public partial class ThisAddIn
    {
        List<BaseWorkbook> _workbookData = new List<BaseWorkbook>();

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
        }

        private bool TryActivateOpenWorkbook(string jsonFilePath)
        {
            var found = _workbookData.FirstOrDefault(x => x.FilePath == jsonFilePath);
            if (found == null)
                return false;

            try
            {
                found.Workbook.Activate();
                return true;
            }
            catch (Exception ex)
            {
                _workbookData.Remove(found);
                MessageBox.Show(ex.Message);
                return false;
            }
        }

        public void OpenFile(string filePath)
        {
            if (TryActivateOpenWorkbook(filePath))
            {
                Recents.Update(filePath);
                return;
            }

            string text;
            try
            {
                text = File.ReadAllText(filePath);
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show($"{filePath}\n{ex.Message}", "JSON 파일 열기");
                return;
            }
            OpenJson(text, filePath);
        }

        public void SaveActiveJsonCopy()
        {
            var active = Application.ActiveWorkbook;
            var document = _workbookData.FirstOrDefault(item => item.Workbook == active);
            if (document == null)
                MessageBox.Show("JSON 편집 문서를 먼저 선택해 주세요.", "Excel Editor");
            else
                document.SaveJsonCopy();
        }

        private void OpenJson(string jsonText, string filePath)
        {
            JsonBaseElement baseElement;
            try
            {
                baseElement = new JsonBaseElement(jsonText);
            }
            catch (JsonReaderException ex)
            {
                MessageBox.Show($"{filePath}\nJSON 구문 오류 ({ex.LineNumber}행 {ex.LinePosition}열)\n{ex.Message}", "JSON 파일 열기");
                return;
            }

            if (!(baseElement.Token is JArray rows))
            {
                MessageBox.Show($"{filePath}\n객체 배열이 필요합니다. 예: [{{\"id\":1}}]\n현재 루트 형식: {baseElement.Token.Type}", "JSON 파일 열기");
                return;
            }

            var invalidRow = rows.FirstOrDefault(row => row.Type != JTokenType.Object);
            if (invalidRow != null)
            {
                MessageBox.Show($"{filePath}\n${invalidRow.Path} 위치에 객체가 필요합니다. 현재 형식: {invalidRow.Type}", "JSON 파일 열기");
                return;
            }

            var jsonTableElement = new JsonTableElement(baseElement);
            OpenJsonTable(jsonTableElement, filePath, jsonText);
            Recents.Update(filePath);
        }

        private void OpenJsonTable(JsonTableElement jsonTableElement, string jsonFilePath, string originalText)
        {
            var workbookData = new TableWorkbook(jsonTableElement, jsonFilePath, originalText);
            workbookData.Open();
            workbookData.Save();
            workbookData.AttachEvents();
            workbookData.Closed += (_s, wData) => _workbookData.Remove(wData);

            _workbookData.Add(workbookData);
        }


        #region VSTO generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }
        
        #endregion
    }
}
