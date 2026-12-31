// Archiveren naar Teams - sleepvenster
// Klein venster dat altijd bovenaan blijft. Bestanden die je erin sleept, worden opgeslagen
// in Teams of OneDrive met voorgestelde metadata (zelfde werking als de knop in Outlook).
// Wordt bij de installatie op de pc zelf gecompileerd (C# 5, .NET Framework 4.x).

using System;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace TeamsArchief
{
    static class Program
    {
        [DllImport("shcore.dll")]
        static extern int SetProcessDpiAwareness(int waarde);
        [DllImport("user32.dll")]
        static extern bool SetProcessDPIAware();

        // Scherpe tekst op schermen met schaal 125% / 150% (anders vergroot Windows het venster wazig)
        static void ZetScherpeWeergave()
        {
            try { SetProcessDpiAwareness(2); }
            catch { try { SetProcessDPIAware(); } catch { } }
        }

        [STAThread]
        static void Main(string[] args)
        {
            string mail = Venster.MailUitLink(args.Length > 0 ? args[0] : null);
            bool nieuw;
            using (Mutex slot = new Mutex(true, "Jaraco.TeamsArchief.Sleepvenster", out nieuw))
            {
                if (!nieuw)
                {
                    // Draait al: dat venster naar voren halen in plaats van een tweede te openen
                    Venster.BrengBestaandNaarVoren(mail);
                    return;
                }
                ZetScherpeWeergave();
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new Venster(mail));
            }
        }
    }

    class Venster : Form
    {
        const string Titel = "Archiveren naar Teams";
        const string Adres = "https://geertjanssen-lang.github.io/Archiveren-teams/outlook-addin/drop.html";
        const string EigenSite = "https://geertjanssen-lang.github.io/";

        readonly string map;
        readonly string instellingen;
        readonly WebView2 web;

        int hoogteKlein;
        int hoogteGroot;
        int breedteKlein;            // klein venster: enkel de sleepzone
        int breedteGroot;            // groot venster: het formulier
        int linksKlein = int.MinValue;
        float schaal = 1f;
        bool groot = false;
        int topKlein = int.MinValue;

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern IntPtr FindWindow(string klasse, string titel);
        [DllImport("user32.dll")]
        static extern bool ShowWindow(IntPtr venster, int opdracht);
        [DllImport("user32.dll")]
        static extern bool SetForegroundWindow(IntPtr venster);

        int Px(int waarde) { return (int)Math.Round(waarde * schaal); }

        public static void BrengBestaandNaarVoren(string mail)
        {
            IntPtr h = FindWindow(null, Titel);
            if (h != IntPtr.Zero)
            {
                ShowWindow(h, 9); // SW_RESTORE
                SetForegroundWindow(h);
                if (mail == null) return;
                CopyData d = new CopyData();
                d.Merk = MailMerk;
                d.Lengte = mail.Length * 2;
                d.Inhoud = Marshal.StringToHGlobalUni(mail);
                try { SendMessage(h, WM_COPYDATA, IntPtr.Zero, ref d); }
                finally { Marshal.FreeHGlobal(d.Inhoud); }
            }
        }

        // Link van de knop in Outlook of in het bedrijfsportaal: teamsarchief://mail/<id>[,<id>...]
        // Enkel tekens die in een mail-ID voorkomen worden aanvaard; de link kan niets anders dan een mail tonen.
        public static string MailUitLink(string link)
        {
            const string begin = "teamsarchief://mail/";
            if (link == null || !link.StartsWith(begin, StringComparison.OrdinalIgnoreCase)) return null;
            string id;
            try { id = Uri.UnescapeDataString(link.Substring(begin.Length)).Trim().TrimEnd('/'); }
            catch { return null; }
            if (id.Length < 20 || id.Length > 8000) return null;
            foreach (char c in id)
                if (!((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || "-_=+/,".IndexOf(c) >= 0)) return null;
            return id;
        }

        const int WM_COPYDATA = 0x004A;
        static readonly IntPtr MailMerk = new IntPtr(0x4A415241);

        [StructLayout(LayoutKind.Sequential)]
        struct CopyData { public IntPtr Merk; public int Lengte; public IntPtr Inhoud; }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        static extern IntPtr SendMessage(IntPtr venster, int bericht, IntPtr w, ref CopyData l);

        string wachtendeMail;        // nog door te geven aan de pagina
        bool paginaKlaar = false;    // de pagina is aangemeld en luistert

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_COPYDATA)
            {
                CopyData d = (CopyData)Marshal.PtrToStructure(m.LParam, typeof(CopyData));
                if (d.Merk == MailMerk && d.Lengte > 0 && d.Lengte <= 16000)
                {
                    string id = MailUitLink("teamsarchief://mail/" + Marshal.PtrToStringUni(d.Inhoud, d.Lengte / 2));
                    if (id != null)
                    {
                        wachtendeMail = id;
                        BeginInvoke((MethodInvoker)GeefMailDoor);
                    }
                    m.Result = new IntPtr(1);
                    return;
                }
            }
            base.WndProc(ref m);
        }

        void GeefMailDoor()
        {
            if (!paginaKlaar || wachtendeMail == null) return;   // de pagina meldt zelf wanneer ze klaar is
            string id = wachtendeMail;
            wachtendeMail = null;
            web.CoreWebView2.PostWebMessageAsString("mail:" + id);
        }

        public Venster(string mail)
        {
            wachtendeMail = mail;
            map = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "TeamsArchief");
            Directory.CreateDirectory(map);
            instellingen = Path.Combine(map, "venster.txt");

            using (Graphics gr = CreateGraphics()) schaal = gr.DpiX / 96f;
            hoogteKlein = Px(100);
            hoogteGroot = Px(720);
            breedteKlein = Px(250);
            breedteGroot = Px(480);

            Text = Titel;
            TopMost = true;              // altijd boven andere vensters
            MaximizeBox = false;
            ShowInTaskbar = true;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimumSize = new Size(Px(180), Px(90));
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.White;

            string ico = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "icon.ico");
            if (File.Exists(ico))
            {
                try { Icon = new Icon(ico); } catch { }
            }

            ClientSize = new Size(breedteKlein, hoogteKlein);
            Rectangle werk = Screen.PrimaryScreen.WorkingArea;
            Location = new Point(werk.Right - Width - Px(24), werk.Bottom - Height - Px(24));
            LeesInstellingen();

            web = new WebView2();
            web.Dock = DockStyle.Fill;
            web.CreationProperties = new CoreWebView2CreationProperties();
            web.CreationProperties.UserDataFolder = Path.Combine(map, "WebView2"); // aanmelding blijft bewaard
            Controls.Add(web);

            Load += VensterGeladen;
            ResizeEnd += delegate { OnthoudHoogte(); };
            FormClosing += delegate { BewaarInstellingen(); };
        }

        async void VensterGeladen(object sender, EventArgs e)
        {
            try
            {
                await web.EnsureCoreWebView2Async(null);
            }
            catch (Exception fout)
            {
                MessageBox.Show(
                    "Het venster kan niet starten omdat Microsoft Edge WebView2 ontbreekt.\n\n" +
                    "Installeer de 'WebView2 Runtime' via https://go.microsoft.com/fwlink/p/?LinkId=2124703 en probeer opnieuw.\n\n" +
                    fout.Message, Titel, MessageBoxButtons.OK, MessageBoxIcon.Error);
                Close();
                return;
            }
            CoreWebView2 kern = web.CoreWebView2;
            kern.Settings.IsStatusBarEnabled = false;
            kern.Settings.IsZoomControlEnabled = true;
            kern.WebMessageReceived += BerichtOntvangen;
            kern.NewWindowRequested += NieuwVensterGevraagd;
            kern.NavigationStarting += NavigatieStart;
            kern.Navigate(Adres);
        }

        // De pagina vraagt een klein (sleepzone) of groot (formulier) venster
        void BerichtOntvangen(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            string bericht;
            try { bericht = e.TryGetWebMessageAsString(); }
            catch { return; }
            if (bericht == "grootte:klein") ZetGrootte(false);
            else if (bericht == "grootte:groot") ZetGrootte(true);
            else if (bericht == "klaar:mail") { paginaKlaar = true; GeefMailDoor(); }
            else if (bericht.StartsWith("naarClaude\n")) NaarClaude(bericht);
        }

        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);
        [DllImport("user32.dll")] static extern void keybd_event(byte vk, byte scan, uint flags, UIntPtr extra);

        static void DrukCtrlV()
        {
            const byte CTRL = 0x11, V = 0x56;
            const uint LOS = 0x0002;
            keybd_event(CTRL, 0, 0, UIntPtr.Zero);
            keybd_event(V, 0, 0, UIntPtr.Zero);
            keybd_event(V, 0, LOS, UIntPtr.Zero);
            keybd_event(CTRL, 0, LOS, UIntPtr.Zero);
        }

        static bool ClaudeVooraan()
        {
            try
            {
                uint pid;
                GetWindowThreadProcessId(GetForegroundWindow(), out pid);
                return Process.GetProcessById((int)pid).ProcessName.ToLowerInvariant().Contains("claude");
            }
            catch { return false; }
        }

        static void DrukEnter()
        {
            const byte ENTER = 0x0D;
            keybd_event(ENTER, 0, 0, UIntPtr.Zero);
            keybd_event(ENTER, 0, 0x0002, UIntPtr.Zero);
        }

        [DllImport("user32.dll")] static extern short GetAsyncKeyState(int toets);

        // Is er sinds de vorige vraag een toets of muisknop ingedrukt? (de muis enkel bewegen telt niet)
        static bool ZelfGetyptOfGeklikt()
        {
            bool ja = false;
            for (int k = 1; k < 255; k++) if (GetAsyncKeyState(k) != 0) ja = true;   // alle toetsen lezen wist hun stand
            return ja;
        }

        // Wacht en geeft false zodra Claude niet meer vooraan staat of de gebruiker zelf typt of klikt
        static bool WachtOngestoord(int ms)
        {
            for (int t = 0; t < ms; t += 100)
            {
                Thread.Sleep(100);
                if (!ClaudeVooraan() || ZelfGetyptOfGeklikt()) return false;
            }
            return true;
        }

        // Na het plakken versturen met Enter, zodra de bestanden opgeladen zijn. Claude negeert Enter tijdens het opladen
        // en in een leeg invoerveld; daarom enkele pogingen. Bij eigen invoer van de gebruiker stopt het meteen,
        // zodat nooit een half getypte vraag verstuurd wordt.
        void VerstuurInClaude(long bytes)
        {
            Thread.Sleep(300);
            ZelfGetyptOfGeklikt();   // eigen Ctrl+V niet meetellen
            Melding("naarClaude:verstuurt");
            int eerste = 3000 + (int)Math.Min(20000, bytes / 1000);   // ongeveer 1 s per MB
            int[] pauzes = new int[] { eerste, 4000, 8000 };
            for (int p = 0; p < pauzes.Length; p++)
            {
                if (!WachtOngestoord(pauzes[p]))
                {
                    Melding(p == 0 ? "naarClaude:niet-verstuurd" : "naarClaude:verstuurd");
                    return;
                }
                DrukEnter();
                Thread.Sleep(300);
                ZelfGetyptOfGeklikt();
            }
            Melding("naarClaude:verstuurd");
        }

        // Wacht (max. 15 s) tot Claude het actieve venster is, laat de chat laden en plakt dan. Nooit in een ander programma.
        void PlakInClaude(long bytes)
        {
            for (int i = 0; i < 60 && !ClaudeVooraan(); i++) Thread.Sleep(250);
            if (!ClaudeVooraan()) { Melding("naarClaude:niet-geplakt"); return; }
            Thread.Sleep(2500);
            if (!ClaudeVooraan()) { Melding("naarClaude:niet-geplakt"); return; }
            try { DrukCtrlV(); }
            catch { Melding("naarClaude:niet-geplakt"); return; }
            VerstuurInClaude(bytes);
        }

        void Melding(string tekst)
        {
            try { BeginInvoke((MethodInvoker)(() => web.CoreWebView2.PostWebMessageAsString(tekst))); } catch { }
        }

        // Bestanden naar Claude Desktop sturen.
        // Bericht: "naarClaude" \n doel (nieuw|link) \n link \n vraag (base64) \n naam TAB inhoud (base64) \n ...
        // Claude laat bij een chat of project geen bestanden meegeven in de link: ze komen op het klembord en worden
        // in het invoerveld geplakt en verstuurd. Dat gebeurt enkel na een klik op "Versturen" in dit venster.
        void NaarClaude(string bericht)
        {
            try
            {
                string[] r = bericht.Split('\n');
                string doel = r[1], link = r[2];
                string vraag = Encoding.UTF8.GetString(Convert.FromBase64String(r[3]));
                string map = Path.Combine(Path.GetTempPath(), "TeamsArchief naar Claude", DateTime.Now.ToString("yyyyMMdd-HHmmss"));
                Directory.CreateDirectory(map);
                StringCollection klembord = new StringCollection();
                List<string> paden = new List<string>();
                for (int i = 4; i < r.Length; i++)
                {
                    if (r[i].Length == 0) continue;
                    int tab = r[i].IndexOf('\t');
                    if (tab < 1) continue;
                    string naam = r[i].Substring(0, tab);
                    foreach (char c in Path.GetInvalidFileNameChars()) naam = naam.Replace(c, '_');
                    string pad = Path.Combine(map, naam);
                    File.WriteAllBytes(pad, Convert.FromBase64String(r[i].Substring(tab + 1)));
                    klembord.Add(pad);
                    paden.Add(pad);
                }
                string url = doel == "nieuw" ? "claude://claude.ai/new" : link;
                if (!url.StartsWith("claude://claude.ai/")) throw new Exception("Dit is geen link naar Claude.");
                if (vraag.Length > 0) url += (url.Contains("?") ? "&" : "?") + "q=" + Uri.EscapeDataString(vraag);
                if (klembord.Count > 0) Clipboard.SetFileDropList(klembord);
                Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
                // Zodra Claude vooraan staat, de bestanden zelf plakken (Ctrl+V) en versturen (Enter)
                bool plakken = paden.Count > 0;
                long bytes = 0;
                foreach (string p in paden) bytes += new FileInfo(p).Length;
                if (plakken) new Thread(delegate() { PlakInClaude(bytes); }) { IsBackground = true }.Start();
                web.CoreWebView2.PostWebMessageAsString("naarClaude:ok:" + paden.Count + ":" + (plakken ? "plakt" : "nieuw"));
            }
            catch (Exception ex)
            {
                try { web.CoreWebView2.PostWebMessageAsString("naarClaude:fout:" + ex.Message); } catch { }
            }
        }

        // Aanmelden bij Microsoft heeft ruimte nodig
        void NavigatieStart(object sender, CoreWebView2NavigationStartingEventArgs e)
        {
            paginaKlaar = false;
            if (!e.Uri.StartsWith(EigenSite, StringComparison.OrdinalIgnoreCase)) ZetGrootte(true);
        }

        // Links (bv. naar opgeslagen bestanden) openen in de gewone browser
        void NieuwVensterGevraagd(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            e.Handled = true;
            try { Process.Start(new ProcessStartInfo(e.Uri) { UseShellExecute = true }); }
            catch { }
        }

        void ZetGrootte(bool nieuwGroot)
        {
            if (WindowState == FormWindowState.Minimized) WindowState = FormWindowState.Normal;
            if (nieuwGroot == groot) return;
            Rectangle werk = Screen.FromControl(this).WorkingArea;
            if (nieuwGroot) { topKlein = Top; linksKlein = Left; }
            groot = nieuwGroot;

            // Formulier: volledige schermhoogte, zodat alle velden zichtbaar zijn
            int rand = Height - ClientSize.Height;   // titelbalk + randen
            int hoogte = groot ? werk.Height - rand : hoogteKlein;
            int breedte = groot ? Math.Min(breedteGroot, werk.Width - Px(40)) : breedteKlein;
            ClientSize = new Size(breedte, hoogte);
            if (groot) Top = werk.Top;

            if (!groot && topKlein != int.MinValue) { Top = topKlein; Left = linksKlein; }   // terug naar de oude plaats
            if (Right > werk.Right) Left = Math.Max(werk.Left, werk.Right - Width);   // binnen het scherm houden
            if (Left < werk.Left) Left = werk.Left;
            if (Bottom > werk.Bottom) Top = Math.Max(werk.Top, werk.Bottom - Height); // binnen het scherm houden
            if (Top < werk.Top) Top = werk.Top;
        }

        void OnthoudHoogte()
        {
            if (WindowState != FormWindowState.Normal) return;
            if (groot) { hoogteGroot = ClientSize.Height; breedteGroot = ClientSize.Width; }
            else { hoogteKlein = ClientSize.Height; breedteKlein = ClientSize.Width; }
            BewaarInstellingen();
        }

        void LeesInstellingen()
        {
            try
            {
                if (!File.Exists(instellingen)) return;
                string[] d = File.ReadAllText(instellingen).Trim().Split(';');
                if (d.Length < 5) return;
                int x = int.Parse(d[0]), y = int.Parse(d[1]);
                if (d.Length >= 6)
                {
                    // Bewaarde formaten (oudere versies bewaarden een groter venster: die negeren we)
                    breedteKlein = Math.Max(Px(180), int.Parse(d[2]));
                    hoogteKlein = Math.Max(Px(90), int.Parse(d[3]));
                    hoogteGroot = Math.Max(Px(300), int.Parse(d[4]));
                    breedteGroot = Math.Max(Px(300), int.Parse(d[5]));
                }
                ClientSize = new Size(breedteKlein, hoogteKlein);
                Rectangle werkPlek = Screen.PrimaryScreen.WorkingArea;
                if (d.Length < 6)
                {
                    // Oud, groter venster: rechteronderhoek op dezelfde plaats houden
                    x += int.Parse(d[2]) - ClientSize.Width;
                    y += int.Parse(d[3]) - ClientSize.Height;
                }
                Rectangle plek = new Rectangle(x, y, Width, Height);
                foreach (Screen s in Screen.AllScreens)
                {
                    if (s.WorkingArea.IntersectsWith(plek)) { Location = new Point(x, y); break; } // enkel als het scherm er nog is
                }
            }
            catch { }
        }

        void BewaarInstellingen()
        {
            try
            {
                if (WindowState != FormWindowState.Normal) return;
                int y = (groot && topKlein != int.MinValue) ? topKlein : Top;
                int x = (groot && linksKlein != int.MinValue) ? linksKlein : Left;
                File.WriteAllText(instellingen, string.Join(";", new string[] {
                    x.ToString(), y.ToString(), breedteKlein.ToString(), hoogteKlein.ToString(), hoogteGroot.ToString(), breedteGroot.ToString() }));
            }
            catch { }
        }
    }
}
