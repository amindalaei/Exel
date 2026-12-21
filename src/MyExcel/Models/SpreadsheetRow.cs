using System.Collections.ObjectModel;

namespace MyExcel.Models;

public sealed class SpreadsheetRow
{
    public SpreadsheetRow(int rowNumber, int columnCount)
    {
        RowNumber = rowNumber;
        Cells = new ObservableCollection<SpreadsheetCell>(
            Enumerable.Range(0, columnCount).Select(_ => new SpreadsheetCell()));
    }

    public int RowNumber { get; }
    public ObservableCollection<SpreadsheetCell> Cells { get; }
}
