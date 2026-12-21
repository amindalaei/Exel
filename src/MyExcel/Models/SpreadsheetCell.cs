using System.ComponentModel;
using System.Runtime.CompilerServices;
using System.Windows;
using System.Windows.Media;

namespace MyExcel.Models;

public sealed class SpreadsheetCell : INotifyPropertyChanged
{
    private string _text = string.Empty;
    private FontFamily _fontFamily = new("Calibri");
    private double _fontSize = 11;
    private FontWeight _fontWeight = FontWeights.Normal;
    private Brush _background = Brushes.Transparent;
    private Brush _foreground = Brushes.Black;
    private TextAlignment _textAlignment = TextAlignment.Left;
    private HorizontalAlignment _horizontalContentAlignment = HorizontalAlignment.Left;

    public event PropertyChangedEventHandler? PropertyChanged;

    public string Text { get => _text; set => SetField(ref _text, value ?? string.Empty); }
    public FontFamily FontFamily { get => _fontFamily; set => SetField(ref _fontFamily, value); }
    public double FontSize { get => _fontSize; set => SetField(ref _fontSize, value); }
    public FontWeight FontWeight { get => _fontWeight; set => SetField(ref _fontWeight, value); }
    public Brush Background { get => _background; set => SetField(ref _background, value); }
    public Brush Foreground { get => _foreground; set => SetField(ref _foreground, value); }
    public TextAlignment TextAlignment { get => _textAlignment; set => SetField(ref _textAlignment, value); }
    public HorizontalAlignment HorizontalContentAlignment { get => _horizontalContentAlignment; set => SetField(ref _horizontalContentAlignment, value); }

    private void SetField<T>(ref T field, T value, [CallerMemberName] string? propertyName = null)
    {
        if (EqualityComparer<T>.Default.Equals(field, value)) return;
        field = value;
        PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(propertyName));
    }
}
