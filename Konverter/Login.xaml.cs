using Dropbox.Api;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Shapes;

namespace Konverter
{
  /// <summary>
  /// Interaktionslogik für Login.xaml
  /// </summary>
  public partial class Login : Window
  {
    #region Variables  
    private const string RedirectUri = "https://localhost/authorize";
    private string DBAppKey = string.Empty;
    private string DBAuthenticationURL = string.Empty;
    private string DBoauth2State = string.Empty;
    #endregion

    #region Properties  
    public string? AccessToken { get; private set; }

    public string? UserId { get; private set; }

    public string? Error { get; private set; }

    public bool Result { get; private set; }
    #endregion


    public Login(string AppKey, string AuthenticationURL, string oauth2State)
    {
      InitializeComponent();
      DBAppKey = AppKey;
      DBAuthenticationURL = AuthenticationURL;
      DBoauth2State = oauth2State;
    }

    public void Navigate()
    {
      try
      {
        if (!string.IsNullOrEmpty(DBAppKey))
        {
          Uri authorizeUri = new Uri(DBAuthenticationURL);
          Browser.Source = authorizeUri;
        }
      }
      catch (Exception)
      {
        throw;
      }
    }

    private void Window_Loaded(object sender, RoutedEventArgs e)
    {
      Dispatcher.BeginInvoke(new Action(Navigate));
      // Navigate();  
    }

    private void Button_Click(object sender, RoutedEventArgs e)
    {
      try
      {
        this.Close();
      }
      catch (Exception)
      {
        throw;
      }

    }

    private void Browser_NavigationCompleted(object sender, Microsoft.Web.WebView2.Core.CoreWebView2NavigationCompletedEventArgs e)
    {
      if (!Browser.Source.ToString().StartsWith(RedirectUri.ToString(), StringComparison.OrdinalIgnoreCase))
      {
        // we need to ignore all navigation that isn't to the redirect uri.  
        return;
      }


      try
      {

        OAuth2Response result = DropboxOAuth2Helper.ParseTokenFragment(Browser.Source);
        if (result.State != DBoauth2State)
        {
          Error = "Dropbox hat eine ungültige Anmeldungsantwort zurückgegeben.";
          return;
        }

        this.AccessToken = result.AccessToken;
        this.UserId = result.Uid;
        this.Result = true;
      }

      catch (ArgumentException ex)
      {
        Error = $"Die Dropbox-Anmeldungsantwort konnte nicht gelesen werden: {ex.Message}";
      }

      finally
      {
        this.Close();
      }
    }
  }
}
