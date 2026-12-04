using System;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Windows.Forms;
using Autodesk.AutoCAD.Runtime;
using AcApp = Autodesk.AutoCAD.ApplicationServices.Application;

namespace KHARibbon
{
    public class KHAUpdateCommand
    {
        const string Title = "KHA Ribbon Update";

        [CommandMethod("KHARIBBONUPDATE")]
        public void Update()
        {
            var ed = AcApp.DocumentManager.MdiActiveDocument?.Editor;
            Assembly me = Assembly.GetExecutingAssembly();
            string curPath = me.Location;
            string dir = Path.GetDirectoryName(curPath)!;
            AssemblyName curName = me.GetName();

            // ---- Pick the new DLL ----
            using var dlg = new OpenFileDialog
            {
                Title = "Select the new KHARibbon.dll",
                Filter = "KHARibbon DLL (*.dll)|*.dll",
                FileName = Path.GetFileName(curPath)
            };
            if (dlg.ShowDialog() != DialogResult.OK) return;
            string newPath = dlg.FileName;

            if (string.Equals(Path.GetFullPath(newPath), Path.GetFullPath(curPath), StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show("That is the DLL currently installed. Select the new build instead.", Title);
                return;
            }

            // ---- Validate it ----
            AssemblyName newName;
            try { newName = AssemblyName.GetAssemblyName(newPath); }
            catch
            {
                MessageBox.Show("The selected file is not a valid .NET DLL.", Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            if (!string.Equals(newName.Name, curName.Name, StringComparison.OrdinalIgnoreCase))
            {
                MessageBox.Show($"Wrong DLL. Expected \"{curName.Name}\" but selected \"{newName.Name}\".", Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            if (MessageBox.Show(
                    $"Installed version:  {curName.Version}\nNew version:          {newName.Version}\n\n" +
                    "Install this update? It takes effect the next time you open Civil 3D.",
                    Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;

            // ---- Optional: button config ----
            string newJson = Path.Combine(Path.GetDirectoryName(newPath)!, "KHARibbon.json");
            string curJson = Path.Combine(dir, "KHARibbon.json");
            bool copyJson = File.Exists(newJson) &&
                MessageBox.Show("A KHARibbon.json was found next to the new DLL.\n\n" +
                                "Replace your current ribbon buttons with it?\n(No = keep your current buttons)",
                                Title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes;

            // ---- Install ----
            string oldPath = curPath + ".old";
            try
            {
                try { if (File.Exists(oldPath)) File.Delete(oldPath); } catch { }
                File.Move(curPath, oldPath);            // rename the loaded DLL
                try { File.Copy(newPath, curPath); }    // drop in the new one
                catch
                {
                    if (!File.Exists(curPath)) File.Move(oldPath, curPath);   // roll back
                    throw;
                }
                if (copyJson) File.Copy(newJson, curJson, true);

                MessageBox.Show("Update installed.\n\nClose and reopen Civil 3D to use the new version.", Title,
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                ed?.WriteMessage($"\nKHARibbon: updated to {newName.Version}. Restart Civil 3D.\n");
            }
            catch (System.Exception ex)
            {
                // Fallback: stage it and copy after Civil 3D closes
                try
                {
                    string pending = curPath + ".pending";
                    File.Copy(newPath, pending, true);
                    if (copyJson) File.Copy(newJson, curJson, true);
                    ScheduleCopyOnExit(pending, curPath);

                    MessageBox.Show("The DLL is locked, so the update was staged.\n\n" +
                                    "It will install automatically after you close Civil 3D.", Title,
                                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                    ed?.WriteMessage("\nKHARibbon: update staged; installs when Civil 3D closes.\n");
                }
                catch (System.Exception ex2)
                {
                    MessageBox.Show($"Update failed:\n{ex.Message}\n{ex2.Message}", Title,
                        MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
            }
        }

        // Hidden PowerShell waits for this acad.exe to exit, then moves the staged DLL into place
        static void ScheduleCopyOnExit(string src, string dest)
        {
            int pid = Process.GetCurrentProcess().Id;
            string q(string s) => s.Replace("'", "''");
            string ps = $"Wait-Process -Id {pid} -ErrorAction SilentlyContinue; Start-Sleep -Seconds 2; " +
                        $"Move-Item -LiteralPath '{q(src)}' -Destination '{q(dest)}' -Force";

            Process.Start(new ProcessStartInfo("powershell.exe",
                $"-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -Command \"{ps}\"")
            { CreateNoWindow = true, UseShellExecute = false });
        }

        // Called at startup to remove leftovers from the last update
        public static void CleanupOldFiles()
        {
            try
            {
                string cur = Assembly.GetExecutingAssembly().Location;
                if (File.Exists(cur + ".old")) File.Delete(cur + ".old");
            }
            catch { }
        }
    }
}