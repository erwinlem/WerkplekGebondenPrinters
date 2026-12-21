using Microsoft.Win32;
using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Data;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Management;
using System.Net;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Timers;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Forms;
using System.Windows.Input;
using System.Windows.Markup;
using System.Windows.Media.Imaging;
using System.Xml;
using Application = System.Windows.Application;
using Button = System.Windows.Controls.Button;
using Control = System.Windows.Controls.Control;
using DataGrid = System.Windows.Controls.DataGrid;
using Image = System.Windows.Controls.Image;
using TextBox = System.Windows.Controls.TextBox;
using Timer = System.Timers.Timer;

namespace WerkplekGebondenPrinter {

    public struct PrinterInfo {
        public string PrinterName;
        public string Description;
        public string Location;
        public string UncName;
    }

    // interface voor het laden van de printer/werkplek mapping & overige opties
    // interface is nodig vanwege de verschillende backends (files/db/etc)
    public interface IConfigLoader {
        string Werkplek { get; set; }
        List<string> Printers { get; set; }
        void LoadPrinters();
        void SavePrinters();
    }

    // haal een lijst op van alle mogelijke printers
    public interface IPrinterLoader {
        List<PrinterInfo> LoadPrinters();
    }

    public class Config {

        private static string hostname_override = null;
        public static string Hostname {
            get {
                // wanneer explorer al geopend is wordt clientname niet geupdate binnen die explorer.exe
                // direct het register uitlezen is betrouwbaarder
                // Omnissa gebruikt ViewClient_Machine_Name
                // Citrix gebruikt CSWorkStationName
                // Windows gebruikt CLIENTNAME environment variable
                var hostname_local ="";
                try {
                    hostname_local = hostname_override
                        ?? (string)Registry.GetValue(@"HKEY_CURRENT_USER\Volatile Environment", "CSWorkStationName", null)
                        ?? (string)Registry.GetValue(@"HKEY_CURRENT_USER\Volatile Environment", "ViewClient_Machine_Name", null)
                        ?? Environment.GetEnvironmentVariable("CLIENTNAME")
                        ?? "HOSTNAME-NOT-FOUND";
                } catch {
                    hostname_local = "ERROR-GETTING-HOSTNAME";
                }
                return hostname_local;
            }
            set {
                hostname_override = value;
            }
        }

        public static Dictionary<string, string> Settings = new Dictionary<string, string> {
            // standaard waarden
            { "CommentFilter", "^(ETK-Medicatie|ETK-LAB|ETK-RODEBALK|ETK-STAM|A4|ETK-Patient|Polsband|PolsbandB|PolsbandK|ETK-PAPO)$" },
            { "ConfigLoaderSQL.connectionString", "Server=SQLSERVER;Database=DATABASE;Trusted_Connection=True;" },
            { "ConfigLoader" , "ConfigLoaderBestand"},
            { "PrinterLoader" , "PrinterLoaderDummy"},
            { "Admin" , "True"}
        };

        public static Config config;
        public IConfigLoader werkplekPrinter;
        public IPrinterLoader printerLoader;

        public Config() {
            werkplekPrinter = (IConfigLoader)Activator.CreateInstance(Assembly.GetExecutingAssembly().GetType("WerkplekGebondenPrinter." + Settings["ConfigLoader"]));
            printerLoader = (IPrinterLoader)Activator.CreateInstance(Assembly.GetExecutingAssembly().GetType("WerkplekGebondenPrinter." + Settings["PrinterLoader"]));
        }

        private List<PrinterInfo> printers;
        public List<PrinterInfo> Printers {
            get {
                if (printers == null) {
                    printers = printerLoader.LoadPrinters();
                }
                return printers;
            }
        }

       public IEnumerable<string> GetInstalledWPGPrinters() {
            try {
                // Zorg ervoor dat er altijd een FQDN wordt gebruikt bij het vergelijken, zo komen ze ook uit het ad rollen.
                // \\printserver1\print1 wordt dan \\printserver1.domein.local\print1
                List<string> p =
                    PrinterSettings.InstalledPrinters
                    .Cast<string>()
                    .Select(item => Regex.Replace(item, @"^\\\\([^\.]*)\\", @"\\$1." + System.Net.NetworkInformation.IPGlobalProperties.GetIPGlobalProperties().DomainName + "\\"))
                    .ToList();
                IEnumerable<string> p2 = p
                .Where(item =>
                    Printers.Where(x =>
                    (x.UncName.Equals(Regex.Replace(item, @"\\\\([^\.]*)\\", @"\\$1." + System.Net.NetworkInformation.IPGlobalProperties.GetIPGlobalProperties().DomainName + "\\"), StringComparison.OrdinalIgnoreCase))).ToList().Count != 0)
                ;
                return p2;
            } catch (Win32Exception) {
                Trace.TraceError("fout printers ophalen, spooler disabled?");
                return new List<string> { "error" };
            }
        }

        public void SaveConfig(List<string> printersNew) {
            werkplekPrinter.Printers = printersNew;
            werkplekPrinter.SavePrinters();
        }

        public void LoadConfig() {
            werkplekPrinter.LoadPrinters();
            ApplyPrintlist(werkplekPrinter.Printers, GetInstalledWPGPrinters());
        }

        public IEnumerable<(string Printer, string Side)> DiffPrinters(IEnumerable<string> printersNew, IEnumerable<string> printersOld) {

            Regex StripDomainRegex = new Regex(@"\.[^\\]+", RegexOptions.Compiled);
            var printersNew2 = printersNew.Select(p => StripDomainRegex.Replace(p, "")); // todo: optioneel vervangen met domeinnaam
            var printersOld2 = printersOld.Select(p => StripDomainRegex.Replace(p, ""));

            Trace.TraceInformation("nieuwe printers : " + string.Join(",", printersNew2));
            Trace.TraceInformation("oude printers : " + string.Join(",", printersOld));
            Trace.TraceInformation("oude printers stripped: " + string.Join(",", printersOld2));
            return printersNew2
                .Union(printersOld2, StringComparer.OrdinalIgnoreCase)
                .Distinct(StringComparer.OrdinalIgnoreCase)
                .Select(p => (
                    Printer: p,
                    Side:
                        printersNew2.Contains(p, StringComparer.OrdinalIgnoreCase) &&
                        printersOld2.Contains(p, StringComparer.OrdinalIgnoreCase) ? "==" :
                        printersNew2.Contains(p, StringComparer.OrdinalIgnoreCase) ? "<=" :
                        printersOld2.Contains(p, StringComparer.OrdinalIgnoreCase) ? "=>" : "?"
                ));

        }

        public void ApplyPrintlist(IEnumerable<string> printersNew, IEnumerable<string> printersOld) {
            var compare = DiffPrinters(printersNew, printersOld);
            foreach (var entry in compare) {
                var printer = entry.Printer;

                Trace.TraceInformation("printer " + entry.Printer);

                switch (entry.Side) {
                    case "==":
                        Trace.TraceInformation("keeping " + printer);
                        break;
                    case "<=":
                        Trace.TraceInformation("printer " + printer + " toevoegen");
                        Config.AddPrinter(printer);
                        Trace.TraceInformation("printer " + printer + " toegevoegd");
                        break;
                    case "=>":
                        Trace.TraceInformation("weg printer " + printer);
                        Config.RemovePrinter(printer);
                        Trace.TraceInformation("weggehaald printer " + printer);
                        break;
                    default:
                        Trace.TraceWarning("Geen idee wat dit is " + printer);
                        break;
                }
            }

            // notificatie popup
            string message = string.Join("\n",
                    compare.Where(item => item.Side != "==")
                        .Select(p => (p.Side == "=>" ? "❌" : "✅") + (p.Printer.Split('\\').Last()))
                    );
            if (message == "") {
                // geen aanpassing, dus geen popup nodig
                return;
            }
            var notifyIcon1 = new NotifyIcon {
                Visible = true,
                Icon = SystemIcons.Information,
                BalloonTipTitle = "Printers zijn aangepast",
                BalloonTipText = message,
                BalloonTipIcon = ToolTipIcon.None
            };
            notifyIcon1.ShowBalloonTip(5000);
        }

        public static void AddPrinter(string printerPath) {
            try {
                Trace.TraceInformation($"Adding Printer {printerPath}");
                var managementClass = new ManagementClass("Win32_Printer");
                var inputParams = managementClass.GetMethodParameters("AddPrinterConnection");
                inputParams["Name"] = printerPath;

                managementClass.InvokeMethod("AddPrinterConnection", inputParams, null);

            } catch (Exception ex) {
                Trace.TraceError($"Failed to add printer {printerPath}: {ex.Message}");
            }
        }

        public static void RemovePrinter(string printerName) {
            try {
                string query = $"SELECT * FROM Win32_Printer WHERE Name = '{printerName.Replace("\\", "\\\\")}'";
                using (var searcher = new ManagementObjectSearcher(query)) {
                    foreach (ManagementObject printer in searcher.Get()) {
                        Trace.TraceInformation($"removing: {printerName}");
                        printer.Delete();
                        Trace.TraceInformation($"Printer removed: {printerName}");
                    }
                }
            } catch (Exception ex) {
                Trace.TraceInformation($"Failed to remove printer {printerName}: {ex.Message}");
            }
        }
    }

    public class WindowData {
        public string TB_Werkplek { get; set; }
        public string TB_Filter { get; set; }

        public void HandleButtonClick(string name, MainWindow window) {
            switch (name) {
                case "butt_reset":
                    window.LoadPrinters();
                    break;
                case "butt_cancel": window.Close(); break;
                case "butt_set":
                    var s = ((DataRowView)((DataGrid)window.FindName("printers")).SelectedItem);
                    if (s != null)
                        window.setPrinter(s.Row[0].ToString());
                    break;
                case "butt_unset":
                    var type = ((DataRowView)((DataGrid)window.FindName("printerType")).SelectedItem).Row[0];
                    window.clearPrinter(type.ToString());
                    break;
                case "butt_ok":
                    window.ApplyChanges();
                    break;
            }
        }
    }

    public class MainWindow : System.Windows.Window {
        private WindowData viewModel = new WindowData();
        private DataTable printerTable = new DataTable() {
            Columns = { "printername", "description", "location" }
        };
        private DataTable printerTypeTable = new DataTable() {
            Columns = { "Type", "Printer", "Location" }
        };
        private string selectedType = "";

        private Timer hostnameChangedWatcher;

        public MainWindow() {
            // standaard marge voor alle elementen
            // Buttons, TextBox, DataGrid, etc.
            // todo: dit kan vast slimmer
            var styleTargets = new (Type type, DependencyProperty property)[] {
                (typeof(Control), Control.MarginProperty),
                (typeof(Button), Button.MarginProperty),
                (typeof(Grid), Grid.MarginProperty),
                (typeof(Image), Image.MarginProperty),
                (typeof(TextBlock), TextBlock.MarginProperty)
            };

            foreach (var (type, dp) in styleTargets) {
                var style = new Style(type);
                style.Setters.Add(new Setter(dp, new Thickness(10)));
                this.Resources.Add(type, style);
            }

            DataContext = viewModel;

            Config.config.LoadConfig();
            LoadPrinters();
            SetupUI();
            this.Title = Assembly.GetEntryAssembly()?.GetName().Name.Replace('-',' ');

            // vang sessionswitch af voor als iemand wisseld van werkplek
            hostnameChangedWatcher = new Timer(1000);
            hostnameChangedWatcher.Elapsed += OnTimedEvent;
            hostnameChangedWatcher.Start();
        }

        string LastHostname = Config.Hostname;
        private void OnTimedEvent(Object source, ElapsedEventArgs e) {
            if (LastHostname != Config.Hostname) {
                Trace.TraceInformation($"hostname is veranderd {LastHostname} -> {Config.Hostname}");
                LastHostname = Config.Hostname;
                this.Dispatcher.BeginInvoke((Action)delegate {
                    Config.config.LoadConfig();
                    LoadPrinters();
                });
            }
        }

        public void clearPrinter(string type) {
            Array.ForEach(printerTypeTable.Select($"Type = '{type}'"), x => x[1] = x[2] = "");
        }

        public void setPrinter(string p) {
            Trace.TraceInformation("Installed Printer: " + p);
            DataRow[] p2 = printerTable.Select("PrinterName = '" + p + "'");
            if (p2.Length == 0) {
                return; // printer niet gevonden in ad
            }
                    ;
            Trace.TraceInformation("type: " + p2[0][1]);
            DataRow[] pt = printerTypeTable.Select("Type = '" + p2[0][1] + "'");
            if (pt.Length == 0) {
                return; // printer type niet gevonden
            }
            pt[0][1] = p;
            pt[0][2] = p2[0][2];
        }

        public void LoadPrinters() {
            viewModel.TB_Werkplek = Config.Hostname;

            printerTable.Clear();

            foreach (var p in Config.config.Printers)
                printerTable.Rows.Add(p.PrinterName, p.Description, p.Location);

            // fill printertypes
            var tmp = Config.config.Printers.GroupBy(x => x.Description)
                      .Select(y => new {
                          Type = y.Key,
                          Printer = "",
                          Location = "",
                      })
                      .OrderBy(x => x.Type);

            printerTypeTable.Clear();

            foreach (var p in tmp) {
                printerTypeTable.Rows.Add(p.Type, p.Printer, p.Location);
                Trace.TraceInformation(p.ToString());
            }

            // computer printers
            try {
                foreach (string printer in Config.config.GetInstalledWPGPrinters()) {
                    setPrinter(printer.Split('\\').Last());
                }
            } catch (Win32Exception e) {
                // printspooler waarschijk disabled, TODO: vullen met dummy
                Trace.TraceError("printspooler waarschijk disabled, fout bij ophalen printers"+e.Message);

            }

            // ververs labeltjes enzo, gaat niet vanzelf.
            var currentData = this.DataContext;
            this.DataContext = null;
            this.DataContext = currentData;
        }

        string xaml = @"
        <Grid xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation'
  xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' Background='{DynamicResource Theme_BackgroundBrush}'>
        <Grid.ColumnDefinitions><ColumnDefinition  Width='*' SharedSizeGroup='A'/><ColumnDefinition  Width='100' SharedSizeGroup='A'/><ColumnDefinition  Width='*' SharedSizeGroup='A'/></Grid.ColumnDefinitions>
        <Grid.RowDefinitions><RowDefinition Height='Auto'/><RowDefinition Height='*'/><RowDefinition Height='*'/><RowDefinition Height='Auto'/></Grid.RowDefinitions>

        <TextBlock Text='Werkplek - ' FontSize='20' Grid.Column='0' Grid.Row='0' />
        <TextBox Name='TB_Werkplek' Text='{Binding TB_Werkplek}' IsReadOnly='True' BorderThickness='0' FontSize='20' Height='24' Grid.Column='0' Grid.Row='0' Margin='108,0,0,0'/>
        <TextBlock Text='Filter:' FontSize='20' TextAlignment='Right' Grid.Column='1' Grid.Row='0' />
        <TextBox Name='TB_Filter' Text='{Binding TB_Filter, UpdateSourceTrigger=PropertyChanged}' FontSize='24' Height='32' IsEnabled='True' Grid.Column='3' Grid.Row='0' />

        <StackPanel Grid.Column='1' Grid.Row='1' Grid.RowSpan='2'>
            <Button Name='butt_set' Content='← GEBRUIK' Height='40'  />
            <Button Name='butt_reset' Content='↺ Herstel' Height='40'  />
            <Button Name='butt_unset' Content='❌ Verwijder' Height='40' />
        </StackPanel>

        <DataGrid Name='printerType' IsReadOnly='True' SelectionMode='Single' CanUserSortColumns='True' Grid.Column='0' Grid.Row='1' AlternatingRowBackground='WhiteSmoke' AlternationCount='2' />
        <Image Name='img_voorbeeld' Grid.Column='0' Grid.Row='2' />

        <DataGrid Name='printers' IsReadOnly='True' SelectionMode='Single' Grid.Column='2' Grid.Row='1' Grid.RowSpan='2' AlternatingRowBackground='WhiteSmoke' AlternationCount='2' />
        <StackPanel Orientation='Horizontal' Grid.Column='0' Grid.Row='3' Grid.ColumnSpan='3' FlowDirection='RightToLeft'>
            <Button Name='butt_cancel' Content='Annuleren' Width='100' Height='40' />
            <Button Name='butt_ok' Content='Toepassen' Width='100' Height='40'/>
        </StackPanel>
</Grid>
";

        private void SetupUI() {
            var reader = XmlReader.Create(new StringReader(xaml));
            var content = (Grid)XamlReader.Load(reader);
            this.Content = content;
            NameScope.SetNameScope(this, NameScope.GetNameScope(content));
            this.DataContext = viewModel;

            // write up the buttons
            foreach (var name in new[] { "set", "unset", "ok", "reset", "cancel" }) {
                var btn = (Button)(this.FindName("butt_" + name));
                btn.Click += (s, e) => viewModel.HandleButtonClick("butt_" + name, this);
            }

            var img = (Image)this.FindName("img_voorbeeld");
            img.Source = LoadImage("voorbeeld/onbekend.png");

            ((TextBox)this.FindName("TB_Filter")).TextChanged += (s, e) => Refresh();
            ((DataGrid)this.FindName("printers")).MouseDoubleClick += (s, e) => viewModel.HandleButtonClick("butt_set", this);


            var grid = ((DataGrid)this.FindName("printerType"));
            grid.SelectionChanged += (s, e) => {
                if (grid.SelectedItem is DataRowView row) {
                    selectedType = row[0].ToString(); // FIXME: "Description"
                    string path = "voorbeeld/" + selectedType + ".png";
                    if (!File.Exists(path)) path = "voorbeeld/onbekend.png";
                    img.Source = LoadImage(path);
                    Refresh();
                }
            };

            ((DataGrid)this.FindName("printers")).ItemsSource = printerTable.DefaultView;
            ((DataGrid)this.FindName("printerType")).ItemsSource = printerTypeTable.DefaultView;

            // admin changes
            if (Config.Settings["Admin"] == "True") {
                ((TextBox)this.FindName("TB_Werkplek")).IsReadOnly = false;
                ((TextBox)this.FindName("TB_Werkplek")).KeyDown += (s, e) => {
                    // pas controleren als iemand op enter drukt anders wordt het wel heel traag
                    if (e.Key == Key.Enter) {
                        TextBox tb = (TextBox)e.Source;
                        tb.Background = System.Windows.Media.Brushes.Blue;
                        try {
                            Dns.GetHostAddresses(tb.Text);
                            Config.Hostname = tb.Text;
                            tb.Background = System.Windows.Media.Brushes.Green;
                        } catch {
                            tb.Background = System.Windows.Media.Brushes.Red;
                        }
                        e.Handled = true;
                    }
                    Trace.TraceInformation("Hostname change");
                };
            }
        }

        public void ApplyChanges() {
            this.Cursor = System.Windows.Input.Cursors.Wait;

            // Get new printers from printerType DataGrid
            var printerTypeGrid = (DataGrid)this.FindName("printerType");
            var printersNew = printerTypeGrid.Items
                .Cast<dynamic>()
                .Where(item => !string.IsNullOrEmpty((string)item.Row[1]))
                .Select(item => (string)item.Row[1])
                .Select(item => Config.config.Printers.Where(x => (x.PrinterName == item)).ToArray()[0].UncName)
                .ToList();

            // eerst config toepassen, dan pas opslaan
            // dit voorkomt dat als er een foute printerdriver/exception is de oude situatie blijft
            Config.config.ApplyPrintlist(printersNew, Config.config.GetInstalledWPGPrinters());
            LoadPrinters();
            Config.config.SaveConfig(printersNew);
            this.Cursor = System.Windows.Input.Cursors.Arrow;

            Trace.TraceInformation("KLAAR!");
        }

        public void Refresh() {
            string filter = "(PrinterName LIKE '%" + viewModel.TB_Filter + "%' OR Location LIKE '%" + viewModel.TB_Filter + "%')";
            if (!string.IsNullOrEmpty(selectedType))
                filter += " AND Description LIKE '" + selectedType + "'";
            printerTable.DefaultView.RowFilter = filter;
        }

        public static BitmapImage LoadImage(string path) {
            // het moet via een memorystream omdat het bestand anders gelocked wordt door xaml
            // gewoon direct toekennen zou een stuk makkelijker zijn
            using (var bmp = new Bitmap(path))
            using (var ms = new MemoryStream()) {
                bmp.Save(ms, System.Drawing.Imaging.ImageFormat.Png);
                ms.Position = 0;
                var img = new BitmapImage();
                img.BeginInit();
                img.StreamSource = ms;
                img.CacheOption = BitmapCacheOption.OnLoad;
                img.EndInit();
                img.Freeze();
                return img;
            }
        }
    }

    public class App : Application {
        class LocalSingleLineListener : TextWriterTraceListener {
            // roep base aan om een stream de maken zonder exclusive lock
            public LocalSingleLineListener(string file) : base(new FileStream(file, FileMode.Append, FileAccess.Write, FileShare.ReadWrite)) {
            }

            public override void TraceEvent(TraceEventCache eventCache, string source,
                                            TraceEventType eventType, int id, string message) {
                // we willen wel dat het op 1 regel past
                WriteLine($"[{source}:{Process.GetCurrentProcess().Id}] {id}: {eventCache.DateTime.ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss")} {eventType}: {message}");
            }
        }

        static bool sync = false;
        // Dit is om de commandline arguments te verwerken bij het runnen van de exe
        // Of de app.config voor als je de test runner draait.

        public static void ParseArguments(NameValueCollection args) {
            ParseArguments(args.AllKeys.SelectMany(k => new[] { k, args[k] }).ToArray());
        }
        public static void ParseArguments(string[] args) {
            for (int i = 0; i < args.Length; i++) {
                switch (args[i]) {
                    case "--CommentFilter":
                    case "--PrinterLoader":
                    case "--ConfigLoader":
                    case "--ConfigLoaderSQL.connectionString":
                        Config.Settings[args[i].Replace("--","")] = args[++i];
                        break;
                    case "-d":
                    case "--debug":
                        Trace.TraceInformation("Debug logging is AAN");
                        break;
                    case "-s":
                    case "--sync":
                        Trace.TraceInformation("printers worden gesynced");
                        sync = true;
                        break;
                    case "--cwd":
                        // in ivanti taak kan je niet makkelijk de current working directory instellen
                        Directory.SetCurrentDirectory(args[++i]);
                        break;
                    case "-l":
                        Trace.Listeners.Add(new LocalSingleLineListener(args[++i]));
                        break;
                    case "--logSQL":
                        Trace.Listeners.Add(new SqlTraceListener());
                        break;
                    default:
                        Trace.TraceError($"Unknown argument: {args[i]}");
                        break;
                }
            }
        }

        [STAThread]
        public static int Main(string[] args) {
            Trace.AutoFlush = true;
            Trace.TraceWarning("Werkplekgebonenprinter wordt opgestart");

            ParseArguments(args);
            Config.config = new Config();

            try {
                if (sync) {
                    Config.config.LoadConfig();
                } else {
                    (new App()).Run(new MainWindow());
                }
            } catch (Exception ex) {
                Trace.TraceError($"Algemene fout: {ex.Message}");
                Trace.TraceError($"stacktrace: {ex.StackTrace}");
            }
            Trace.TraceWarning("Werkplekgebonenprinter wordt afgesloten");
            return 0;
        }
    }
}
