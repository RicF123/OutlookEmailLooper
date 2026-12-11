using System;
using System.Collections.Generic;
using System.Drawing;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net.Mail;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;

class Mailer : Form
{
    readonly ComboBox accounts = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
    readonly TextBox to = new TextBox(), subject = new TextBox();
    readonly RichTextBox body = new RichTextBox { ScrollBars = RichTextBoxScrollBars.Vertical, AcceptsTab = true, EnableAutoDragDrop = true, DetectUrls = true };
    readonly TextBox manualRecipients = new TextBox { Multiline = true, ScrollBars = ScrollBars.Vertical };
    string[] importedAddresses = new string[0];
    readonly ListBox preview = new ListBox();
    readonly Label status = new Label { AutoSize = true };
    readonly List<object> outlookAccounts = new List<object>();
    dynamic outlook;
    bool sending;
    bool checkingUpdates;
    Button updateButton;
    Uri availableUpdate;

    async void CheckUpdates(bool interactive)
    {
        if (checkingUpdates) return;
        try
        {
            if (availableUpdate != null && interactive)
            {
                if (MessageBox.Show(this, "Neue Version auf GitHub herunterladen? Das Programm bleibt geöffnet.", Text,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                    Process.Start(new ProcessStartInfo(availableUpdate.AbsoluteUri) { UseShellExecute = true });
                return;
            }

            checkingUpdates = true;
            updateButton.Enabled = false;
            Uri release = await ReleaseUpdates.FindUpdate();
            if (IsDisposed) return;
            availableUpdate = release;
            if (release != null)
                updateButton.Text = "Update verfügbar";
            else if (interactive)
                MessageBox.Show(this, "Keine neuere veröffentlichte Version gefunden.", Text);
        }
        catch (Exception ex)
        {
            if (interactive && !IsDisposed)
            {
                string detail = ex is System.Threading.Tasks.TaskCanceledException
                    ? "GitHub hat nicht innerhalb von 15 Sekunden geantwortet."
                    : ex.GetBaseException().Message;
                if (MessageBox.Show(this, "Update-Prüfung fehlgeschlagen.\n\n" + detail +
                    "\n\nAktuelle Version auf GitHub im Browser öffnen?", Text,
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning) == DialogResult.Yes)
                {
                    try { Process.Start(new ProcessStartInfo(ReleaseUpdates.ReleasesPage) { UseShellExecute = true }); }
                    catch (Exception browserError) { MessageBox.Show(this, browserError.Message, Text); }
                }
            }
        }
        finally
        {
            checkingUpdates = false;
            if (!IsDisposed) updateButton.Enabled = true;
        }
    }

    [STAThread]
    static void Main(string[] args)
    {
        if (args.Length == 2 && args[0] == "--test")
        {
            foreach (string value in Import(args[1])) Console.WriteLine(value);
            return;
        }
        ReleaseUpdates.ConfigureTransport();
        Application.EnableVisualStyles();
        Application.Run(new Mailer());
    }

    Mailer()
    {
        Text = "Excel-Serienmail für Outlook";
        ClientSize = new Size(1080, 700);
        MinimumSize = new Size(820, 540);
        StartPosition = FormStartPosition.CenterScreen;
        AutoScaleDimensions = new SizeF(96F, 96F);
        AutoScaleMode = AutoScaleMode.Dpi;
        WindowState = FormWindowState.Maximized;
        Font = new Font("Segoe UI", 10);
        BackColor = Color.FromArgb(240, 244, 249);
        ForeColor = Color.FromArgb(24, 39, 61);

        var root = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(24, 14, 24, 20), ColumnCount = 1 };
        Controls.Add(root);
        var title = Heading("Excel-Serienmail für Outlook");
        title.Font = new Font("Segoe UI Semibold", 21);
        var header = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, Margin = Padding.Empty };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 220));
        title.Dock = DockStyle.Fill;
        header.Controls.Add(title, 0, 0);
        updateButton = Button("Updates prüfen", delegate { CheckUpdates(true); });
        updateButton.Dock = DockStyle.Fill;
        updateButton.Margin = new Padding(3, 10, 3, 8);
        header.Controls.Add(updateButton, 1, 0);
        Add(root, header, 58);
        Shown += delegate { CheckUpdates(false); };

        var columns = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty };
        columns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 70));
        columns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30));
        Add(root, columns, 100, SizeType.Percent);

        var message = Card();
        message.Margin = new Padding(0, 0, 14, 0);
        columns.Controls.Add(message, 0, 0);
        Add(message, Heading("Nachricht"), 32);
        var accountRow = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 2, Margin = Padding.Empty };
        accountRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 57));
        accountRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 43));
        accountRow.RowStyles.Add(new RowStyle(SizeType.Absolute, 25));
        accountRow.RowStyles.Add(new RowStyle(SizeType.Absolute, 34));
        accountRow.Controls.Add(Caption("Absenderkonto in Outlook Classic"), 0, 0);
        accountRow.Controls.Add(Caption("An · deine E-Mail-Adresse"), 1, 0);
        accounts.Dock = DockStyle.Fill;
        to.Dock = DockStyle.Fill;
        accountRow.Controls.Add(accounts, 0, 1);
        accountRow.Controls.Add(to, 1, 1);
        Add(message, accountRow, 60);
        Add(message, Button("Outlook-Konten laden", LoadAccounts), 36);
        accounts.SelectedIndexChanged += delegate { to.Text = (string)accounts.SelectedItem ?? ""; };
        Add(message, Caption("Betreff"), 26);
        Add(message, subject, 34);
        Add(message, Caption("Mailtext"), 26);
        Add(message, body, 100, SizeType.Percent);
        body.Font = new Font("Segoe UI", 11);
        body.BackColor = Color.White;
        body.BorderStyle = BorderStyle.FixedSingle;
        body.KeyDown += delegate(object sender, KeyEventArgs e)
        {
            if (e.KeyData != (Keys.Control | Keys.V) && e.KeyData != (Keys.Shift | Keys.Insert)) return;
            e.SuppressKeyPress = true;
            try { PasteBody(); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
        };
        Add(message, Button("Aus Zwischenablage einfügen", PasteBody), 38);

        var recipients = Card();
        columns.Controls.Add(recipients, 1, 0);
        Add(recipients, Heading("BCC-Empfänger"), 32);
        Add(recipients, Button("Excel-Datei auswählen (.xlsx)", LoadFile), 38);
        Add(recipients, Caption("Adressen eingeben oder einfügen"), 26);
        manualRecipients.AccessibleName = "Manuelle BCC-Adressen";
        Add(recipients, manualRecipients, 76);
        Add(recipients, Caption("Je Zeile oder durch Komma getrennt"), 25);
        Add(recipients, Caption("Vorschau · eine Nachricht je Adresse"), 30);
        manualRecipients.TextChanged += delegate { UpdateRecipients(); };
        Add(recipients, preview, 100, SizeType.Percent);
        preview.IntegralHeight = false;
        preview.HorizontalScrollbar = true;
        preview.BorderStyle = BorderStyle.FixedSingle;
        UpdateRecipients();
        Add(recipients, status, 58);
        Add(recipients, Button("Versand prüfen und starten", Send, true), 44);
        FormClosing += delegate(object sender, FormClosingEventArgs e) { e.Cancel = sending; };
    }

    static TableLayoutPanel Card()
    {
        return new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(15),
            BackColor = Color.White, Margin = Padding.Empty };
    }

    Label Heading(string text)
    {
        return new Label { Text = text, Font = new Font("Segoe UI Semibold", 14),
            TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
    }

    Label Caption(string text)
    {
        return new Label { Text = text, ForeColor = Color.FromArgb(65, 81, 102),
            TextAlign = ContentAlignment.BottomLeft, AutoEllipsis = true, Dock = DockStyle.Fill };
    }

    void PasteBody()
    {
        body.Focus();
        if (Clipboard.ContainsData(DataFormats.Rtf))
        {
            body.Paste(DataFormats.GetFormat(DataFormats.Rtf));
            return;
        }
        if (Clipboard.ContainsText()) body.SelectedText = Clipboard.GetText();
    }

    static void Add(TableLayoutPanel layout, Control control, int height, SizeType size = SizeType.Absolute)
    {
        int row = layout.RowCount++;
        layout.RowStyles.Add(new RowStyle(size, height));
        control.Dock = DockStyle.Fill;
        layout.Controls.Add(control, 0, row);
    }

    Button Button(string label, Action action, bool primary = false)
    {
        var button = new Button { Text = label, FlatStyle = FlatStyle.Flat, Cursor = Cursors.Hand,
            BackColor = primary ? Color.FromArgb(25, 82, 166) : Color.FromArgb(233, 240, 250),
            ForeColor = primary ? Color.White : Color.FromArgb(23, 62, 117), UseVisualStyleBackColor = false };
        button.FlatAppearance.BorderSize = 0;
        button.Click += delegate {
            try { action(); }
            catch (Exception ex) { MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Error); }
        };
        return button;
    }

    void LoadAccounts()
    {
        accounts.Items.Clear();
        outlookAccounts.Clear();
        Type type = Type.GetTypeFromProgID("Outlook.Application");
        if (type == null)
            throw new InvalidOperationException("Bitte Outlook Classic installieren und das Firmenkonto dort einrichten.");
        outlook = Activator.CreateInstance(type);
        dynamic collection = outlook.Session.Accounts;
        for (int i = 1; i <= (int)collection.Count; i++)
        {
            dynamic account = collection.Item(i);
            string address = account.SmtpAddress;
            if (!Valid(address)) continue;
            outlookAccounts.Add((object)account);
            accounts.Items.Add(address);
        }
        if (accounts.Items.Count == 0) throw new InvalidOperationException("Im klassischen Outlook wurde kein E-Mail-Konto gefunden.");
        if (accounts.Items.Count == 1) accounts.SelectedIndex = 0;
    }

    void LoadFile()
    {
        using (var dialog = new OpenFileDialog { Filter = "Excel-Arbeitsmappe (*.xlsx)|*.xlsx" })
        {
            if (dialog.ShowDialog(this) != DialogResult.OK) return;
            importedAddresses = Import(dialog.FileName);
            UpdateRecipients();
        }
    }

    static string[] ManualAddresses(string entries)
    {
        return entries.Split(new[] { '\r', '\n', ',', ';', '\t' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(entry => entry.Trim()).Where(entry => entry.Length > 0).ToArray();
    }

    void UpdateRecipients()
    {
        string[] manual = ManualAddresses(manualRecipients.Text);
        string[] addresses = importedAddresses.Concat(manual.Where(Valid))
            .Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        preview.BeginUpdate();
        try
        {
            preview.Items.Clear();
            preview.Items.AddRange(addresses);
        }
        finally { preview.EndUpdate(); }

        int invalid = manual.Count(address => !Valid(address));
        status.Text = addresses.Length + " BCC-Adressen in der Vorschau.";
        if (invalid > 0)
            status.Text += Environment.NewLine + "Bitte ungültige Einträge korrigieren (" + invalid + ").";
    }
    static bool Valid(string address)
    {
        if (String.IsNullOrWhiteSpace(address) || !address.Contains("@")) return false;
        try { return new MailAddress(address).Address == address; }
        catch (FormatException) { return false; }
    }

    static XDocument ReadXml(ZipArchiveEntry entry)
    {
        using (var stream = entry.Open())
        using (var reader = XmlReader.Create(stream, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null }))
            return XDocument.Load(reader);
    }

    static string CellText(XElement element)
    {
        return String.Concat(element.Descendants().Where(x => x.Name.LocalName == "t" &&
            !x.Ancestors().Any(parent => parent.Name.LocalName == "rPh")).Select(x => x.Value));
    }

    static string[] Import(string path)
    {
        var found = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var result = new List<string>();
        using (var archive = ZipFile.OpenRead(path))
        {
            var strings = archive.GetEntry("xl/sharedStrings.xml");
            var shared = strings == null ? new string[0] : ReadXml(strings).Root.Elements().Select(CellText).ToArray();
            var sheets = archive.Entries.Where(x => Regex.IsMatch(x.FullName, @"^xl/worksheets/[^/]+\.xml$")).ToArray();
            if (sheets.Length == 0) throw new InvalidDataException("Die Datei enthält keine Excel-Tabellenblätter.");
            foreach (var sheet in sheets)
            {
                var root = ReadXml(sheet).Root;
                var ns = root.Name.Namespace;
                foreach (var cell in root.Descendants(ns + "c"))
                {
                    string kind = (string)cell.Attribute("t");
                    string value = (string)cell.Element(ns + "v") ?? "";
                    if (kind == "inlineStr") value = CellText(cell);
                    if (kind == "s")
                    {
                        int index;
                        if (!Int32.TryParse(value, out index) || index < 0 || index >= shared.Length) continue;
                        value = shared[index];
                    }
                    value = value.Trim();
                    if (Valid(value) && found.Add(value)) result.Add(value);
                }
            }
        }
        return result.ToArray();
    }

    static void InsertUsingOutlookEditor(dynamic item, byte[] formattedBody)
    {
        string path = Path.Combine(Path.GetTempPath(), "OutlookEmailLooper-" + Guid.NewGuid().ToString("N") + ".rtf");
        bool displayed = false;
        try
        {
            using (var file = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                file.Write(formattedBody, 0, formattedBody.Length);

            item.BodyFormat = 2;
            item.Display(false);
            displayed = true;
            dynamic document = item.GetInspector.WordEditor;
            dynamic range = document.Content;
            range.InsertFile(path, Type.Missing, false, false, false);
        }
        catch
        {
            if (displayed)
            {
                try { item.Close(1); }
                catch (System.Runtime.InteropServices.COMException) { }
            }
            throw;
        }
        finally
        {
            try { File.Delete(path); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }
    async void Send()
    {
        if (sending) return;
        string invalid = ManualAddresses(manualRecipients.Text).FirstOrDefault(address => !Valid(address));
        if (invalid != null)
        {
            MessageBox.Show(this, "Bitte diese BCC-Adresse korrigieren: " + invalid, Text);
            manualRecipients.Focus();
            return;
        }
        string recipient = to.Text.Trim();
        if (accounts.SelectedIndex < 0 || !Valid(recipient) || preview.Items.Count == 0 ||
            String.IsNullOrWhiteSpace(subject.Text) || String.IsNullOrWhiteSpace(body.Text))
        {
            MessageBox.Show(this, "Bitte Outlook-Konto, eigene Empfängeradresse, mindestens eine BCC-Adresse, Betreff und Mailtext angeben.", Text);
            return;
        }
        string[] addresses = preview.Items.Cast<string>().ToArray();
        if (MessageBox.Show(this, "Über " + accounts.SelectedItem + " werden " + addresses.Length +
            " einzelne Nachrichten an " + recipient + " übergeben. Jede enthält eine Adresse im BCC. Jetzt senden?",
            Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return;

        byte[] formattedBody = Encoding.ASCII.GetBytes(body.Rtf);
        bool useOutlookEditor = false;
        int sent = 0;
        string step = "Nachricht erstellen";
        sending = true;
        Controls[0].Enabled = false;
        try
        {
            foreach (string address in addresses)
            {
                status.Text = sent + " von " + addresses.Length + " an Outlook übergeben …";
                await System.Threading.Tasks.Task.Yield();
                step = "Nachricht erstellen";
                dynamic item = outlook.CreateItem(0);
                try
                {
                    step = "Absenderkonto setzen";
                    object mail = item;
                    mail.GetType().InvokeMember("SendUsingAccount",
                        System.Reflection.BindingFlags.PutRefDispProperty, null, mail,
                        new[] { outlookAccounts[accounts.SelectedIndex] });

                    step = "Empfänger und Betreff setzen";
                    item.To = recipient;
                    item.BCC = address;
                    item.Subject = subject.Text;
                    step = "Formatierten Mailtext einsetzen";
                    if (!useOutlookEditor)
                    {
                        try
                        {
                            item.BodyFormat = 3;
                            mail.GetType().InvokeMember("RTFBody",
                                System.Reflection.BindingFlags.PutDispProperty, null, mail,
                                new object[] { formattedBody });
                        }
                        catch (Exception ex)
                        {
                            if (ex.GetBaseException().HResult != unchecked((int)0x80070057)) throw;
                            useOutlookEditor = true;
                        }
                    }
                    if (useOutlookEditor)
                    {
                        step = "Formatierten Mailtext im Outlook-Editor einsetzen";
                        InsertUsingOutlookEditor(item, formattedBody);
                    }
                    step = "Nachricht an Outlook übergeben";
                    item.Send();
                    sent++;
                }
                finally { System.Runtime.InteropServices.Marshal.ReleaseComObject((object)item); }
            }
            status.Text = sent + " Nachrichten an Outlook übergeben.";
        }
        catch (Exception ex)
        {
            status.Text = sent + " von " + addresses.Length + " an Outlook übergeben.";
            Exception cause = ex.GetBaseException();
            MessageBox.Show(this, status.Text + "\nAbbruch bei " + addresses[Math.Min(sent, addresses.Length - 1)] +
                "\nSchritt: " + step + "\nFehlercode: 0x" + cause.HResult.ToString("X8") +
                ". Prüfe in Outlook den Postausgang und die gesendeten Elemente vor einem erneuten Versand.\n\n" + ex.Message,
                Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        finally
        {
            Controls[0].Enabled = true;
            sending = false;
        }
    }
}
