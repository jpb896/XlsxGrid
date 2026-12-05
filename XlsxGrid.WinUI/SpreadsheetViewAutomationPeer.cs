using Microsoft.UI.Xaml;
using Microsoft.UI.Xaml.Automation;
using Microsoft.UI.Xaml.Automation.Peers;
using Microsoft.UI.Xaml.Automation.Provider;

namespace XlsxGrid.WinUI;

/// <summary>
/// UI Automation peer for <see cref="SpreadsheetView"/>. The grid is drawn by hand, so without a peer a
/// screen reader sees nothing. This peer reports the control as a "spreadsheet" whose name carries the
/// sheet and active cell address, and whose value (Value pattern) is the active cell's content.
/// Selection changes raise Name/Value/focus events so Narrator reads the new cell.
/// </summary>
internal sealed class SpreadsheetViewAutomationPeer : FrameworkElementAutomationPeer, IValueProvider
{
    private readonly SpreadsheetView _owner;
    private string _lastName = "";
    private string _lastValue = "";

    public SpreadsheetViewAutomationPeer(SpreadsheetView owner) : base(owner)
    {
        _owner = owner;
    }

    protected override string GetClassNameCore() => nameof(SpreadsheetView);

    // Custom (not DataGrid): we don't implement the Grid/Table patterns that role implies.
    protected override AutomationControlType GetAutomationControlTypeCore() => AutomationControlType.Custom;

    protected override string GetLocalizedControlTypeCore() => "spreadsheet";

    protected override string GetNameCore()
    {
        string name = base.GetNameCore();
        if (string.IsNullOrEmpty(name)) name = "Spreadsheet";

        var sheet = _owner.ActiveSheet;
        return sheet == null ? name : $"{name}, sheet {sheet.Name}, cell {_owner.ActiveCellAddress}";
    }

    protected override string GetHelpTextCore() =>
        "Use the arrow keys to move between cells. Type or press F2 to edit. Press Control and Tab to leave the spreadsheet.";

    protected override object? GetPatternCore(PatternInterface patternInterface) =>
        patternInterface == PatternInterface.Value ? this : base.GetPatternCore(patternInterface);

    // ---- IValueProvider: the active cell ----

    public bool IsReadOnly => _owner.IsReadOnly || !_owner.IsEnabled;

    public string Value => _owner.ActiveCellValueText;

    public void SetValue(string value)
    {
        if (!_owner.IsEnabled || _owner.IsReadOnly) throw new ElementNotEnabledException();
        _owner.SetActiveCellValueText(value);
    }

    /// <summary>Raises the property and focus events that make a screen reader announce the active cell.</summary>
    internal void NotifyActiveCellChanged()
    {
        string oldName = _lastName, oldValue = _lastValue;
        string newName = GetNameCore(), newValue = Value;
        _lastName = newName;
        _lastValue = newValue;

        if (oldName != newName)
            RaisePropertyChangedEvent(AutomationElementIdentifiers.NameProperty, oldName, newName);
        if (oldValue != newValue)
            RaisePropertyChangedEvent(ValuePatternIdentifiers.ValueProperty, oldValue, newValue);
        if (_owner.FocusState != FocusState.Unfocused)
            RaiseAutomationEvent(AutomationEvents.AutomationFocusChanged);
    }
}
