using EeCommon;
using JkwExtensions;
using Microsoft.Office.Core;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using static ExcelEditorAddIn.ColumnSetting;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelEditorAddIn
{
    public class TableWorksheet : BaseWorksheet
    {
        ITableElement TableElement { get; }
        private readonly IObjectElement[] _rows;
        private readonly HashSet<string> _stringFields = new HashSet<string>();
        private readonly string _defaultNumberFormat;
        private bool _writingDisplay;

        List<(string PropertyName, ElementType ElementType, double? Width)> ColumnPropertyInfo = new List<(string PropertyName, ElementType ElementType, double? Width)>();

        ContextMenu_Column _columnContextMenu;
        ColumnMenuInfo _columnMenuInfo;

        public TableWorksheet(ITableElement element, BaseWorkbook workbook, Excel.Worksheet worksheet, string path, Metadata metadata)
            : base(element, workbook, worksheet, path, metadata)
        {
            TableElement = element;
            _rows = element.Elements.ToArray();
            _defaultNumberFormat = (string)worksheet.Cell(2, 1).NumberFormat;

            ApplyMetadata();
            SpreadElement();
            AttachEvents();
            CreateContextMenus();

            Worksheet.Protect(
                UserInterfaceOnly: true,
                AllowFiltering: true);
        }

        private void SpreadElement()
        {
            var sheet = Worksheet;
            var table = TableElement;
            var meta = Metadata;
            var columnSetting = meta.GetColumnSetting(Path);

            // title
            #region Title
            ColumnPropertyInfo = table.Properties
                .OrderBy(property => property, new ColumnComparer(columnSetting))
                .Select(property =>
                {
                    var columnSettingData = columnSetting?.GetOrderData(property.PropertyName);
                    return (property.PropertyName, property.ElementType, columnSettingData?.Width);
                })
                .ToList();

            ColumnPropertyInfo.ForEach((propertyInfo, index) =>
            {
                var column = index + 1;
                var cell = sheet.Cell(1, column);
                cell.Value2 = propertyInfo.PropertyName;
            });

            // Auto filter, Auto fit
            if (ColumnPropertyInfo.Count > 0)
            {
                sheet.Cell(1, 1).AutoFilter(1, VisibleDropDown: true);
                sheet.Range[sheet.Cell(1, 1), sheet.Cell(1, ColumnPropertyInfo.Count)].Columns.AutoFit();
            }

            ColumnPropertyInfo.ForEach((propertyInfo, index) =>
            {
                var column = index + 1;
                var cell = sheet.Cell(1, column);
                if (propertyInfo.Width.HasValue)
                {
                    cell.ColumnWidth = propertyInfo.Width.Value;
                }
            });

            _columnSetting = new ColumnSetting
            {
                Path = Path,
                OrderWidthList = ColumnPropertyInfo
                    .Select((x, i) => new { Cell = sheet.Cell(1, i + 1), x.PropertyName, x.Width })
                    .Select(x => new OrderWidth { Name = x.PropertyName, Width = (double)x.Cell.ColumnWidth })
                    .ToList(),
            };
            #endregion

            // values
            if (table.Any && ColumnPropertyInfo.Count > 0)
            {
                var minCell = sheet.Cell(2, 1);
                var maxCell = sheet.Cell(1 + table.Length, ColumnPropertyInfo.Count);
                Excel.Range valuesRange = sheet.Range[minCell, maxCell];
                valuesRange.Locked = false;
                FormatColumns();
                var help = valuesRange.Validation;
                help.Add(Excel.XlDVType.xlValidateInputOnly);
                help.InputTitle = "JSON 셀 편집";
                help.InputMessage = "Delete는 기존 속성을 null로 바꿉니다. 빈 셀을 두 번 눌러 속성 없음, null, 빈 문자열 중 하나를 선택할 수 있습니다.";
                help.ShowInput = true;
                var nextRow = 2;
                foreach (var values in table.GetExcelArrayBlocks(ColumnPropertyInfo.Select(x => x.PropertyName)))
                {
                    var lastRow = nextRow + values.GetLength(0) - 1;
                    sheet.Range[sheet.Cell(nextRow, 1), sheet.Cell(lastRow, ColumnPropertyInfo.Count)].Value2 = values;
                    nextRow = lastRow + 1;
                }

                // FreezePans 틀고정
                sheet.Cell(2, 1).Select();
                Globals.ThisAddIn.Application.ActiveWindow.FreezePanes = true;
            }

        }

        private static void AppendRow(List<(int First, int Last)> runs, int row)
        {
            var last = runs.Count - 1;
            if (last >= 0 && runs[last].Last == row - 1)
                runs[last] = (runs[last].First, row);
            else
                runs.Add((row, row));
        }

        private sealed class ColumnFormat
        {
            public int Number;
            public bool HasOtherValues;
            public readonly List<(int First, int Last)> Nested = new List<(int, int)>();
            public readonly List<(int First, int Last)> Text = new List<(int, int)>();
        }

        private Excel.Range ColumnRange(int column, int firstRow, int lastRow)
        {
            return Worksheet.Range[Worksheet.Cell(firstRow, column), Worksheet.Cell(lastRow, column)];
        }

        private void FormatColumns()
        {
            var columns = ColumnPropertyInfo.Select((p, i) => (p.PropertyName, Format: new ColumnFormat { Number = i + 1 }))
                .ToDictionary(c => c.PropertyName, c => c.Format);

            for (var index = 0; index < _rows.Length; index++)
            {
                foreach (var property in _rows[index].Properties)
                {
                    var column = columns[property.Key];
                    if (property.Value is IValueElement value)
                    {
                        if (value.ValueType == EeCommon.ValueType.String)
                            AppendRow(column.Text, index + 2);
                        else if (value.ValueType != EeCommon.ValueType.Null)
                        {
                            column.HasOtherValues = true;
                            if (value.ValueType == EeCommon.ValueType.Integer && value.GetExcelValue() is string)
                                AppendRow(column.Text, index + 2);
                        }
                    }
                    else
                    {
                        column.HasOtherValues = true;
                        AppendRow(column.Nested, index + 2);
                    }
                }
            }
            foreach (var entry in columns)
            {
                var column = entry.Value;
                if (column.Text.Count > 0 && !column.HasOtherValues)
                {
                    _stringFields.Add(entry.Key);
                    ColumnRange(column.Number, 2, _rows.Length + 1).NumberFormat = "@";
                }
                else
                {
                    foreach (var run in column.Text)
                        ColumnRange(column.Number, run.First, run.Last).NumberFormat = "@";
                }
                foreach (var run in column.Nested)
                {
                    var cells = ColumnRange(column.Number, run.First, run.Last);
                    cells.Locked = true;
                    cells.Interior.Color = System.Drawing.ColorTranslator.ToOle(System.Drawing.Color.Gainsboro);
                }
            }
        }

        private void AttachEvents()
        {
            Worksheet.BeforeDoubleClick += Worksheet_BeforeDoubleClick;
            //Worksheet.BeforeRightClick += Worksheet_BeforeRightClick;
            Worksheet.Change += Worksheet_Change;
        }

        private void CreateContextMenus()
        {
            _columnContextMenu = ContextMenuFactory.CreateColumnMenu(Guid.NewGuid().ToString());
            _columnContextMenu.AddProperty += ColumnContextMenu_AddProperty;
        }

        private void ColumnContextMenu_AddProperty(object sender, EventArgs e)
        {
            var info = _columnMenuInfo;
            if (info == null)
                return;

            MessageBox.Show($"{info.Address}_{info.BeginColumn}_{info.EndColumn}");
        }

        protected override bool BeforeColumnRightClick(ColumnMenuInfo info)
        {
            _columnMenuInfo = info;
            _columnContextMenu.Show();
            return true;
        }

        private void Worksheet_Change(Excel.Range Target)
        {
            if (_writingDisplay)
                return;
            foreach (Excel.Range cell in Target.Cells)
            {
                WorksheetChanged(cell);
            }
        }

        /// <summary> cell의 변경을 element에 반영한다.  </summary>
        /// <param name="cell">변경된 셀: 반드시 셀 하나여야한다.</param>
        private void WorksheetChanged(Excel.Range cell)
        {
            if (!TryGetCellInfo(cell, out var parentObject, out var fieldName))
            {
                // 영역 바깥을 수정한 경우
                return;
            }

            object previousValue = null;

            try
            {
                if (parentObject.TryGetProperty(fieldName, out var element))
                {
                    previousValue = element.GetExcelValue();
                    if (!(element is IValueElement valueElement))
                    {
                        WriteDisplay(cell, previousValue);
                        return;
                    }
                    valueElement.UpdateValue((object)cell.Value, (object)cell.Value2);
                }
                else
                {
                    object input = cell.Value2;
                    if (input == null)
                        return;
                    var newValue = _stringFields.Contains(fieldName)
                        ? TableElement.CreateValueElement(input, input, EeCommon.ValueType.String)
                        : TableElement.CreateValueElement((object)cell.Value, input);
                    parentObject.Add(fieldName, newValue);
                }
                OnChange();
            }
            catch (Exception ex)
            {
                WriteDisplay(cell, previousValue);
                MessageBox.Show(ex.Message);
            }
        }

        private void WriteDisplay(Excel.Range cell, object value)
        {
            _writingDisplay = true;
            try
            {
                cell.Value2 = value;
            }
            finally
            {
                _writingDisplay = false;
            }
        }

        private void Worksheet_BeforeDoubleClick(Excel.Range Target, ref bool Cancel)
        {
            if (!TryGetCellInfo(Target, out var row, out var key))
                return;

            row.TryGetProperty(key, out var element);
            if (element != null && !(element is IValueElement))
            {
                Cancel = true;
                MessageBox.Show("중첩된 객체와 배열은 읽기 전용입니다.", "Excel Editor");
                return;
            }
            var value = (IValueElement)element;
            if (value != null && value.ValueType != EeCommon.ValueType.Null &&
                !(value.ValueType == EeCommon.ValueType.String && Equals(value.GetExcelValue(), string.Empty)))
                return;

            Cancel = true;
            var current = value == null ? BlankState.Missing :
                value.ValueType == EeCommon.ValueType.Null ? BlankState.Null : BlankState.EmptyString;
            var selected = SelectBlankState(key, current);
            if (selected == current)
                return;

            Target.NumberFormat = selected == BlankState.EmptyString || _stringFields.Contains(key) ? "@" : _defaultNumberFormat;
            WriteDisplay(Target, null);
            SetBlankState(row, key, value, selected);
            OnChange();
        }

        private enum BlankState { Missing, Null, EmptyString }

        private void SetBlankState(IObjectElement row, string key, IValueElement existing, BlankState state)
        {
            if (state == BlankState.Missing)
            {
                row.Remove(key);
                return;
            }
            var text = state == BlankState.EmptyString ? string.Empty : null;
            if (existing == null)
                row.Add(key, TableElement.CreateValueElement(text, text, EeCommon.ValueType.String));
            else
                existing.UpdateValue(text, text);
        }

        private static BlankState SelectBlankState(string key, BlankState current)
        {
            using (var dialog = new Form
            {
                Text = "JSON 빈 값 편집",
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MinimizeBox = false,
                MaximizeBox = false,
                ShowInTaskbar = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink
            })
            {
                var layout = new FlowLayoutPanel
                {
                    AutoSize = true, FlowDirection = FlowDirection.TopDown,
                    WrapContents = false, Padding = new Padding(12)
                };
                dialog.Controls.Add(layout);
                layout.Controls.Add(new Label { Text = key, AutoSize = true, UseMnemonic = false,
                    MaximumSize = new System.Drawing.Size(420, 0) });
                var missing = new RadioButton { Text = "속성 없음 (키 제거)", AutoSize = true, Checked = current == BlankState.Missing };
                var explicitNull = new RadioButton { Text = "null", AutoSize = true, Checked = current == BlankState.Null };
                var emptyString = new RadioButton { Text = "빈 문자열 (\"\")", AutoSize = true, Checked = current == BlankState.EmptyString };
                layout.Controls.AddRange(new Control[] { missing, explicitNull, emptyString });
                var buttons = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
                var ok = new Button { Text = "적용", DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "취소", DialogResult = DialogResult.Cancel };
                buttons.Controls.AddRange(new Control[] { ok, cancel });
                layout.Controls.Add(buttons);
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;
                if (dialog.ShowDialog() != DialogResult.OK)
                    return current;
                return missing.Checked ? BlankState.Missing : explicitNull.Checked ? BlankState.Null : BlankState.EmptyString;
            }
        }

        private bool TryGetCellInfo(Excel.Range cell,
            out IObjectElement objectElement,
            out string propertyName)
        {
            var row = cell.Row - 2;
            var column = cell.Column - 1;
            if (row >= 0 && row < _rows.Length && column >= 0 && column < ColumnPropertyInfo.Count)
            {
                objectElement = _rows[row];
                propertyName = ColumnPropertyInfo[column].PropertyName;

                return true;
            }
            objectElement = null;
            propertyName = null;
            return false;
        }

        private void ApplyMetadata()
        {
            var columnSetting = Metadata.GetColumnSetting(Path);

            if (columnSetting != null)
            {

            }
        }

        public override void UpdateMetadata()
        {
            base.UpdateMetadata();

            var sheet = Worksheet;

            var currentColumnSetting = new ColumnSetting
            {
                Path = Path,
                OrderWidthList = ColumnPropertyInfo
                    .Select((x, i) => new { Cell = sheet.Cell(1, i + 1), x.PropertyName })
                    .Select(x => new OrderWidth { Name = x.PropertyName, Width = (double)x.Cell.ColumnWidth })
                    .ToList(),
            };

            if (currentColumnSetting != _columnSetting)
            {
                _columnSetting = currentColumnSetting;
                Metadata.SetColumnSetting(currentColumnSetting);
            }
        }
    }
}
