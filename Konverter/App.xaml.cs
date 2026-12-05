using System.Windows;
using Application = System.Windows.Application;

namespace Konverter
{
  /// <summary>
  /// Interaction logic for App.xaml
  /// </summary>
  public partial class App : Application
  {
    public App()
    {
      GemeindeliedParser.Initialize();
    }

    protected override void OnExit(ExitEventArgs e)
    {
      DropboxBandliedService.Dispose();
      base.OnExit(e);
    }
  }
}