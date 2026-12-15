using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows.Input;
using System.Windows.Media.Imaging;
using Autodesk.AutoCAD.Runtime;
using Autodesk.Windows;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

[assembly: ExtensionApplication(typeof(KHARibbon.RibbonApp))]
[assembly: CommandClass(typeof(KHARibbon.RibbonCommands))]
[assembly: CommandClass(typeof(KHARibbon.AutoLabelCommand))]
[assembly: CommandClass(typeof(KHARibbon.KHAUpdateCommand))]

namespace KHARibbon
{
    // ---------- Config model (KHARibbon.json) ----------
    public class ButtonDef
    {
        public string Label { get; set; } = "";
        public string Command { get; set; } = "";
        public string Tooltip { get; set; } = "";
        public string Icon { get; set; } = "";       // e.g. "rwlabel_32.png" (small buttons use rwlabel_16.png if it exists)
        public bool Large { get; set; } = true;      // false = small icon with the label beside it
        public bool SlideOut { get; set; } = false;  // true = put in the panel's ▼ dropdown
    }

    public class PanelDef
    {
        public string Title { get; set; } = "";
        public List<ButtonDef> Buttons { get; set; } = new();
    }

    public class RibbonConfig
    {
        public string TabTitle { get; set; } = "KHA Scripts";
        public List<PanelDef> Panels { get; set; } = new();
    }

    // ---------- Loads on NETLOAD / startup ----------
    public class RibbonApp : IExtensionApplication
    {
        internal const string TabId = "KHA_SCRIPTS_TAB";

        public void Initialize()
        {
            KHAUpdateCommand.CleanupOldFiles();
            AcApp.Idle += OnIdle;                       // wait until ribbon exists
            AcApp.SystemVariableChanged += OnSysVar;    // rebuild on workspace switch
        }

        private void OnIdle(object? sender, EventArgs e)
        {
            if (ComponentManager.Ribbon == null) return;
            AcApp.Idle -= OnIdle;
            RibbonBuilder.Build();
        }

        private void OnSysVar(object? sender, Autodesk.AutoCAD.ApplicationServices.SystemVariableChangedEventArgs e)
        {
            if (e.Name.Equals("WSCURRENT", StringComparison.OrdinalIgnoreCase))
                RibbonBuilder.Build();
        }

        public void Terminate() { }
    }

    // ---------- Builds the tab ----------
    internal static class RibbonBuilder
    {
        static string Dir => Path.GetDirectoryName(Assembly.GetExecutingAssembly().Location)!;
        static string ConfigPath => Path.Combine(Dir, "KHARibbon.json");

        public static void Build()
        {
            RibbonControl ribbon = ComponentManager.Ribbon;
            if (ribbon == null) return;

            RibbonTab? old = ribbon.FindTab(RibbonApp.TabId);
            if (old != null) ribbon.Tabs.Remove(old);

            RibbonConfig cfg = LoadConfig();
            var tab = new RibbonTab { Title = cfg.TabTitle, Id = RibbonApp.TabId };
            ribbon.Tabs.Add(tab);

            foreach (PanelDef p in cfg.Panels)
            {
                var src = new RibbonPanelSource { Title = p.Title };
                bool breakAdded = false;

                // Small buttons (Large = false) are grouped into a row panel, 3 per column,
                // like the Export Points / Transfer Points buttons in Civil 3D.
                RibbonRowPanel? rowPanel = null;
                int inColumn = 0;

                void FlushRow()
                {
                    if (rowPanel != null) { src.Items.Add(rowPanel); rowPanel = null; inColumn = 0; }
                }

                // normal buttons first, slide-out buttons after the break
                foreach (ButtonDef b in p.Buttons.OrderBy(x => x.SlideOut))
                {
                    if (b.SlideOut)
                    {
                        FlushRow();
                        if (!breakAdded)
                        {
                            src.Items.Add(new RibbonPanelBreak());   // everything after this goes in the ▼ dropdown
                            breakAdded = true;
                        }
                        src.Items.Add(MakeButton(b));
                    }
                    else if (b.Large)
                    {
                        FlushRow();
                        src.Items.Add(MakeButton(b));
                    }
                    else
                    {
                        if (inColumn == 3) FlushRow();               // 3 small buttons per column
                        rowPanel ??= new RibbonRowPanel();
                        if (inColumn > 0) rowPanel.Items.Add(new RibbonRowBreak());
                        rowPanel.Items.Add(MakeButton(b));
                        inColumn++;
                    }
                }
                FlushRow();

                tab.Panels.Add(new RibbonPanel { Source = src });
            }
        }

        static RibbonButton MakeButton(ButtonDef b)
        {
            var btn = new RibbonButton
            {
                Text = b.Label,
                ShowText = true,
                CommandParameter = b.Command,
                CommandHandler = new SendCommandHandler(),
                Size = b.Large ? RibbonItemSize.Large : RibbonItemSize.Standard,
                Orientation = b.Large ? System.Windows.Controls.Orientation.Vertical
                                      : System.Windows.Controls.Orientation.Horizontal,
                ToolTip = string.IsNullOrWhiteSpace(b.Tooltip) ? b.Label : b.Tooltip
            };

            BitmapImage? big = LoadImage(b.Icon, false);
            BitmapImage? small = LoadImage(b.Icon, true);
            if (big != null || small != null)
            {
                btn.LargeImage = big ?? small;      // used by large buttons
                btn.Image = small ?? big;           // used by small buttons (16 px if available)
                btn.ShowImage = true;
            }
            return btn;
        }

        // Loads Icons\<name>. For small buttons it first looks for the 16 px version:
        // rwlabel_32.png -> rwlabel_16.png (falls back to the 32 px file if there is no _16 file).
        static BitmapImage? LoadImage(string name, bool small)
        {
            if (string.IsNullOrWhiteSpace(name)) return null;

            string file = name;
            if (small)
            {
                string alt = Regex.Replace(name, @"_32(\.png)$", "_16$1", RegexOptions.IgnoreCase);
                if (alt != name && File.Exists(Path.Combine(Dir, "Icons", alt))) file = alt;
            }

            string path = Path.Combine(Dir, "Icons", file);
            return File.Exists(path) ? new BitmapImage(new Uri(path)) : null;
        }

        static RibbonConfig LoadConfig()
        {
            var opts = new JsonSerializerOptions
            {
                PropertyNameCaseInsensitive = true,
                ReadCommentHandling = JsonCommentHandling.Skip,
                AllowTrailingCommas = true,
                WriteIndented = true
            };
            try
            {
                if (File.Exists(ConfigPath))
                    return JsonSerializer.Deserialize<RibbonConfig>(File.ReadAllText(ConfigPath), opts) ?? new RibbonConfig();
            }
            catch (System.Exception ex)
            {
                AcApp.DocumentManager.MdiActiveDocument?.Editor
                    .WriteMessage($"\nKHARibbon: error reading JSON - {ex.Message}\n");
            }
            return new RibbonConfig();
        }
    }

    // ---------- Button click -> command line ----------
    public class SendCommandHandler : ICommand
    {
        public event EventHandler? CanExecuteChanged { add { } remove { } }
        public bool CanExecute(object? parameter) => true;

        public void Execute(object? parameter)
        {
            if (parameter is not RibbonButton btn || btn.CommandParameter is not string cmd
                || string.IsNullOrWhiteSpace(cmd)) return;

            var doc = AcApp.DocumentManager.MdiActiveDocument;
            if (doc == null) return;

            if (!cmd.EndsWith(" ")) cmd += " ";
            doc.SendStringToExecute("\x03\x03" + cmd, true, false, true); // ESC ESC + command
        }
    }

    // ---------- Utility command ----------
    public class RibbonCommands
    {
        [CommandMethod("KHARIBBONRELOAD")]
        public void Reload()
        {
            RibbonBuilder.Build();
            AcApp.DocumentManager.MdiActiveDocument?.Editor.WriteMessage("\nKHA ribbon reloaded.\n");
        }
    }
}
