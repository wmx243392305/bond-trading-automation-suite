using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace BondTradeFiller
{
    static class Program
    {
        [DllImport("user32.dll")]
        private static extern bool SetProcessDPIAware();

        [STAThread]
        static void Main(string[] args)
        {
            try { SetProcessDPIAware(); } catch { }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            string initialFile = null;
            if (args != null && args.Length > 0 && File.Exists(args[0]))
            {
                initialFile = args[0];
            }
            Application.Run(new MainForm(initialFile));
        }
    }
}
