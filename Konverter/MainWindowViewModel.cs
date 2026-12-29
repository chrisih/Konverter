using DevExpress.Mvvm;
using DevExpress.Mvvm.UI;
using Microsoft.Office.Interop.PowerPoint;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows;
using System.Windows.Input;
using ExcelApp = Microsoft.Office.Interop.Excel.Application;
using PowerPointApp = Microsoft.Office.Interop.PowerPoint.Application;

namespace Konverter
{
  public class MainWindowViewModel : ViewModelBase
  {
    public MainWindowViewModel()
    {
      BrowseExcelCommand = new DelegateCommand(BrowseExcel);
      BrowseStreamCommand = new DelegateCommand(BrowseStream);
      BrowseBeamerCommand = new DelegateCommand(BrowseBeamer);
      BrowseOutputDirectoryCommand = new DelegateCommand(BrowseOutputDirectory);
      OpenExcelCommand = new DelegateCommand(OpenExcel);
      OpenStreamCommand = new DelegateCommand(OpenStream);
      OpenBeamerCommand = new DelegateCommand(OpenBeamer);
      CreateCommand = new AsyncCommand(Create, CanCreate);
      ImportWordCommand = new AsyncCommand(ImportWordSchedule, CanImportWord);

      ExcelSheetFileName = Properties.Settings.Default.ExcelTemplate;
      StreamTemplateFileName = Properties.Settings.Default.StreamTemplate;
      BeamerTemplateFileName = Properties.Settings.Default.BeamerTemplate;
      OutputDirectory = string.IsNullOrWhiteSpace(Properties.Settings.Default.OutputDirectory)
        ? Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments)
        : Properties.Settings.Default.OutputDirectory;
    }

    public ICommand OpenBeamerCommand { get; }

    private void OpenBeamer()
    {
      var app = new PowerPointApp();
      app.Presentations.Open(BeamerTemplateFileName);
    }

    public ICommand OpenStreamCommand { get; }

    private void OpenStream()
    {
      var app = new PowerPointApp();
      app.Presentations.Open(StreamTemplateFileName);
    }

    public ICommand OpenExcelCommand { get; }

    private void OpenExcel()
    {
      ExcelApp? app = null;
      Microsoft.Office.Interop.Excel.Workbooks? workbooks = null;
      Microsoft.Office.Interop.Excel.Workbook? workbook = null;

      try
      {
        app = new ExcelApp();
        workbooks = app.Workbooks;
        workbook = workbooks.Open(ExcelSheetFileName);
        app.Visible = true;
        app.WindowState = Microsoft.Office.Interop.Excel.XlWindowState.xlNormal;
      }
      finally
      {
        try
        {
          if (workbook != null)
            Marshal.ReleaseComObject(workbook);
        }
        finally
        {
          try
          {
            if (workbooks != null)
              Marshal.ReleaseComObject(workbooks);
          }
          finally
          {
            if (app != null)
              Marshal.ReleaseComObject(app);
          }
        }
      }
    }

    public ICommand BrowseExcelCommand { get; }
    private void BrowseExcel()
    {
      var svc = new OpenFileDialogService();
      svc.Multiselect = false;
      svc.CheckFileExists = true;
      svc.Filter = "Excel-Dateien|*.xls*";
      if (svc.ShowDialog())
        ExcelSheetFileName = svc.GetFullFileName();
    }

    public ICommand BrowseStreamCommand { get; }
    private void BrowseStream()
    {
      var svc = new OpenFileDialogService();
      svc.Multiselect = false;
      svc.CheckFileExists = true;
      svc.Filter = "PowerPoint-Vorlagen|*.potx";
      if (svc.ShowDialog())
        StreamTemplateFileName = svc.GetFullFileName();
    }

    public ICommand BrowseBeamerCommand { get; }
    private void BrowseBeamer()
    {
      var svc = new OpenFileDialogService();
      svc.Multiselect = false;
      svc.CheckFileExists = true;
      svc.Filter = "PowerPoint-Vorlagen|*.potx";
      if (svc.ShowDialog())
        BeamerTemplateFileName = svc.GetFullFileName();
    }

    public ICommand BrowseOutputDirectoryCommand { get; }

    private void BrowseOutputDirectory()
    {
      using var dialog = new System.Windows.Forms.FolderBrowserDialog
      {
        Description = "Ordner für die erstellten PowerPoints auswählen",
        SelectedPath = OutputDirectory
      };

      if (dialog.ShowDialog() == System.Windows.Forms.DialogResult.OK)
        OutputDirectory = dialog.SelectedPath;
    }

    public ICommand ImportWordCommand { get; }

    private bool CanImportWord() => File.Exists(ExcelSheetFileName);

    private async Task ImportWordSchedule()
    {
      var wordDialog = new OpenFileDialogService
      {
        Multiselect = false,
        CheckFileExists = true,
        Filter = "Word-Dokumente|*.docx"
      };
      if (!wordDialog.ShowDialog())
        return;

      var wordFile = wordDialog.GetFullFileName();
      var saveDialog = new Microsoft.Win32.SaveFileDialog
      {
        AddExtension = true,
        DefaultExt = ".xlsx",
        Filter = "Excel-Arbeitsmappe|*.xlsx",
        InitialDirectory = Directory.Exists(OutputDirectory) ? OutputDirectory : Path.GetDirectoryName(wordFile),
        FileName = Path.GetFileNameWithoutExtension(wordFile) + "-vorlaeufig.xlsx",
        OverwritePrompt = true
      };
      if (saveDialog.ShowDialog() != true)
        return;

      try
      {
        var schedule = WordScheduleImporter.ReadDocx(wordFile);
        var outputFile = saveDialog.FileName;
        await RunInSta(() => WordScheduleImporter.WriteWorkbook(ExcelSheetFileName, outputFile, schedule));
        ExcelSheetFileName = outputFile;
        var reviewCount = schedule.Rows.Count(row => row.Type == null);
        System.Windows.MessageBox.Show(
          $"Der vorläufige Ablauf wurde gespeichert:\n{outputFile}\n\n{reviewCount} Zeilen sind mit 'PRÜFEN' markiert und müssen manuell ergänzt werden.",
          "Word-Ablauf importiert",
          System.Windows.MessageBoxButton.OK,
          System.Windows.MessageBoxImage.Information);
      }
      catch (Exception ex)
      {
        System.Windows.MessageBox.Show(
          ex.Message,
          "Fehler beim Word-Import",
          System.Windows.MessageBoxButton.OK,
          System.Windows.MessageBoxImage.Error);
      }
    }

    public ICommand CreateCommand { get; }
    private bool CanCreate()
    {
      if (!File.Exists(ExcelSheetFileName))
        return false;
      if (!File.Exists(StreamTemplateFileName) && !File.Exists(BeamerTemplateFileName))
        return false;
      return true;
    }

    private static DateTime ReadServiceDate(Microsoft.Office.Interop.Excel.Workbook schedule)
    {
      Microsoft.Office.Interop.Excel.Sheets? worksheets = null;
      Microsoft.Office.Interop.Excel.Worksheet? processSheet = null;
      Microsoft.Office.Interop.Excel.Range? dateCell = null;

      try
      {
        worksheets = schedule.Worksheets;
        processSheet = worksheets[2] as Microsoft.Office.Interop.Excel.Worksheet
          ?? throw new InvalidOperationException("Die Excel-Ablaufmappe muss ein zweites Arbeitsblatt enthalten.");
        dateCell = processSheet.Range["A1"];
        var value = dateCell.Value2;
        if (value is double serialDate)
          return DateTime.FromOADate(serialDate).Date;

        if (DateTime.TryParseExact(
          value?.ToString(),
          "yyyy-MM-dd",
          System.Globalization.CultureInfo.InvariantCulture,
          System.Globalization.DateTimeStyles.None,
          out var serviceDate))
          return serviceDate.Date;

        throw new InvalidDataException(
          "Das Gottesdienst-Datum fehlt. Bitte in Zelle A1 als JJJJ-MM-TT eintragen oder eine Word-Datei mit der Überschrift 'Gottesdienst am <Datum>' importieren.");
      }
      finally
      {
        if (dateCell != null)
          Marshal.ReleaseComObject(dateCell);
        if (processSheet != null)
          Marshal.ReleaseComObject(processSheet);
        if (worksheets != null)
          Marshal.ReleaseComObject(worksheets);
      }
    }

    private static bool ConfirmOverwriteIfExists(string outputFile)
    {
      if (!File.Exists(outputFile))
        return true;

      return System.Windows.Application.Current.Dispatcher.Invoke(() =>
        System.Windows.MessageBox.Show(
          $"Die PowerPoint-Datei '{Path.GetFileName(outputFile)}' ist bereits vorhanden. Soll sie überschrieben werden?",
          "PowerPoint-Datei überschreiben?",
          System.Windows.MessageBoxButton.YesNo,
          System.Windows.MessageBoxImage.Warning,
          System.Windows.MessageBoxResult.No) == System.Windows.MessageBoxResult.Yes);
    }

    private async Task Create()
    {
      try
      {
        var outputDirectory = OutputDirectory;

        await RunInSta(() =>
        {
          Directory.CreateDirectory(outputDirectory);
          ExcelApp? sharedExcel = null;
          Microsoft.Office.Interop.Excel.Workbooks? workbooks = null;
          Microsoft.Office.Interop.Excel.Workbook? sharedSchedule = null;
          PowerPointApp? sharedPowerPoint = null;
          var hasSavedPresentation = false;

          try
          {
            sharedExcel = new ExcelApp();
            workbooks = sharedExcel.Workbooks;
            sharedSchedule = workbooks.Open(ExcelSheetFileName, 0, true);
            var datePrefix = ReadServiceDate(sharedSchedule)
              .ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture);
            Marshal.ReleaseComObject(workbooks);
            workbooks = null;
            sharedPowerPoint = new PowerPointApp();
            sharedPowerPoint.Visible = Microsoft.Office.Core.MsoTriState.msoTrue;

            if (File.Exists(StreamTemplateFileName))
            {
              var outputFile = Path.Combine(outputDirectory, $"{datePrefix}-Stream.pptx");
              if (ConfirmOverwriteIfExists(outputFile))
              {
                var converter = new Converter(ExcelSheetFileName, StreamTemplateFileName, sharedExcel, sharedSchedule, sharedPowerPoint);
                var presentation = converter.Convert(PpSlideSizeType.ppSlideSizeOnScreen16x9);
                presentation.SaveAs(
                  outputFile,
                  PpSaveAsFileType.ppSaveAsOpenXMLPresentation,
                  Microsoft.Office.Core.MsoTriState.msoTrue);
                hasSavedPresentation = true;
                System.Windows.Application.Current.Dispatcher.Invoke(() => Converter = converter);
              }
            }

            if (File.Exists(BeamerTemplateFileName))
            {
              var outputFile = Path.Combine(outputDirectory, $"{datePrefix}-Beamer.pptx");
              if (ConfirmOverwriteIfExists(outputFile))
              {
                var converter = new Converter(ExcelSheetFileName, BeamerTemplateFileName, sharedExcel, sharedSchedule, sharedPowerPoint);
                var presentation = converter.Convert(PpSlideSizeType.ppSlideSizeOnScreen);
                presentation.SaveAs(
                  outputFile,
                  PpSaveAsFileType.ppSaveAsOpenXMLPresentation,
                  Microsoft.Office.Core.MsoTriState.msoTrue);
                hasSavedPresentation = true;
                System.Windows.Application.Current.Dispatcher.Invoke(() => Converter = converter);
              }
            }
          }
          finally
          {
            try
            {
              if (workbooks != null)
                Marshal.ReleaseComObject(workbooks);
            }
            finally
            {
              try
              {
                sharedSchedule?.Close(0);
              }
              finally
              {
                try
                {
                  if (sharedSchedule != null)
                    Marshal.ReleaseComObject(sharedSchedule);
                }
                finally
                {
                  try
                  {
                    sharedExcel?.Quit();
                  }
                  finally
                  {
                    try
                    {
                      if (sharedExcel != null)
                        Marshal.ReleaseComObject(sharedExcel);
                    }
                    finally
                    {
                      if (sharedPowerPoint != null)
                      {
                        try
                        {
                          if (!hasSavedPresentation)
                            sharedPowerPoint.Quit();
                        }
                        finally
                        {
                          Marshal.ReleaseComObject(sharedPowerPoint);
                        }
                      }
                    }
                  }
                }
              }
            }
          }
        });
      }
      catch (Exception ex)
      {
        System.Windows.Application.Current.Dispatcher.Invoke(() =>
          System.Windows.MessageBox.Show(ex.Message, "Fehler beim Erzeugen", System.Windows.MessageBoxButton.OK, System.Windows.MessageBoxImage.Error));
      }
    }

    private static Task RunInSta(Action work)
    {
      var completion = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
      var thread = new Thread(() =>
      {
        try
        {
          work();
          completion.TrySetResult(true);
        }
        catch (Exception ex)
        {
          completion.TrySetException(ex);
        }
      });

      thread.SetApartmentState(ApartmentState.STA);
      thread.IsBackground = true;
      thread.Start();
      return completion.Task;
    }

    public Converter Converter
    {
      get => GetValue<Converter>();
      set => SetValue(value);
    }

    public string ExcelSheetFileName
    {
      get => GetValue<string>();
      set => SetValue(value, SaveExcelFileName);
    }

    public string StreamTemplateFileName
    {
      get => GetValue<string>();
      set => SetValue(value, SaveStreamFileName);
    }

    public string BeamerTemplateFileName
    {
      get => GetValue<string>();
      set => SetValue(value, SaveBeamerFileName);
    }

    public string OutputDirectory
    {
      get => GetValue<string>();
      set => SetValue(value, SaveOutputDirectory);
    }

    private void SaveExcelFileName()
    {
      Properties.Settings.Default.ExcelTemplate = ExcelSheetFileName;
      Properties.Settings.Default.Save();
    }

    private void SaveStreamFileName()
    {
      Properties.Settings.Default.StreamTemplate = StreamTemplateFileName;
      Properties.Settings.Default.Save();
    }

    private void SaveBeamerFileName()
    {
      Properties.Settings.Default.BeamerTemplate = BeamerTemplateFileName;
      Properties.Settings.Default.Save();
    }

    private void SaveOutputDirectory()
    {
      Properties.Settings.Default.OutputDirectory = OutputDirectory;
      Properties.Settings.Default.Save();
    }
  }
}
