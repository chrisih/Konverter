using DevExpress.Mvvm;
using Microsoft.Office.Core;
using Microsoft.Office.Interop.Excel;
using Microsoft.Office.Interop.PowerPoint;
using Action = System.Action;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using PowerPointApp = Microsoft.Office.Interop.PowerPoint.Application;

namespace Konverter;

public class Converter : ViewModelBase
{
  private readonly string _excelFile;
  private readonly string _templateFile;
  private readonly ExcelApp? _sharedExcel;
  private readonly Workbook? _sharedSchedule;
  private readonly PowerPointApp? _sharedPowerPoint;
  private bool _ownsScheduleAndApplications;

  public Converter(string excelFile, string templateFile)
  {
    _excelFile = excelFile;
    _templateFile = templateFile;
  }

  public Converter(string excelFile, string templateFile, ExcelApp excel, Workbook schedule, PowerPointApp powerPoint)
  {
    _excelFile = excelFile;
    _templateFile = templateFile;
    _sharedExcel = excel;
    _sharedSchedule = schedule;
    _sharedPowerPoint = powerPoint;
  }

  public Presentation Convert(PpSlideSizeType? type = null)
  {
    var completed = false;

    try
    {
      _ownsScheduleAndApplications = _sharedExcel == null;

      if (_sharedExcel != null)
      {
        Excel = _sharedExcel;
        Schedule = _sharedSchedule;
        PowerPoint = _sharedPowerPoint;
      }
      else
      {
        Execute(() => Excel = new ExcelApp());
        Execute(() => PowerPoint = new PowerPointApp());
        Execute(() => Schedule = Excel.Workbooks.Open(_excelFile, 0, true));
      }
      Execute(() => Result = PowerPoint.Presentations.Add(MsoTriState.msoCTrue));
      Execute(() => Result.ApplyTemplate(_templateFile));
      if (type != null)
        Result.PageSetup.SlideSize = type.Value;
      Execute(() =>
      {
        ProcessSheet = Schedule.Worksheets.Count >= 2
          ? Schedule.Worksheets[2] as Worksheet
          : null;
        if (ProcessSheet == null)
          throw new InvalidOperationException("Die Excel-Arbeitsmappe muss mindestens zwei Arbeitsblätter enthalten.");
      });
      Execute(() => CustomLayouts = GetLayouts().ToList());

      IterateAndCreateSlides();
      completed = true;
      return Result;
    }
    finally
    {
      if (_ownsScheduleAndApplications)
      {
        if (Schedule != null)
          Schedule.Close(0);
        if (Excel != null)
          Excel.Quit();
      }
      if (!completed && PowerPoint != null)
        PowerPoint.Quit();
    }
  }

  private void IterateAndCreateSlides()
  {
    var values = ProcessSheet.Range["B4:G199"].Value2 as object[,];
    if (values == null)
      return;

    for (int index = 1; index <= values.GetLength(0); index++)
    {
      if (values[index, 1] == null)
        continue;

      var converter = new SingleRowConverter(
        values[index, 1],
        values[index, 3],
        values[index, 2],
        values[index, 4],
        values[index, 5],
        values[index, 6],
        CustomLayouts);
      converter.Convert(Result, Execute);
    }
  }

  private IEnumerable<CustomLayout> GetLayouts()
  {
    foreach (CustomLayout l in Result.SlideMaster.CustomLayouts)
      yield return l;
  }

  private void Execute(Action act)
  {
    Progress++;
    act();
    Progress++;
  }

  private List<CustomLayout> CustomLayouts { get; set; }
  private Presentation Result { get; set; }
  private Workbook Schedule { get; set; }
  private Worksheet ProcessSheet { get; set; }
  private PowerPointApp PowerPoint { get; set; }
  private ExcelApp Excel { get; set; }

  public int Progress
  {
    get => GetValue<int>();
    set => SetValue(value);
  }
}