using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using Microsoft.Web.WebView2.WinForms;

namespace JuteMac_Apps
{
    // The second part of the Purchase Order page: choose the client, drop a PDF, pick a file from the folder tree
    // and follow every item of it.
    public partial class PurchaseOrderView
    {
        private ComboBox cboClient;
        private Panel dropZone;
        private bool dragOver;
        private TreeView tree;
        private TextBox tbSearch;
        private bool fillingTree;

        [System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);
        private Label lblOrderTitle, lblPill, lblSummary, lblEmpty;
        private Panel poNumberRow;
        private ComboBox cboPoYear;
        private bool loadingYear;
        private const string AllYearsText = "All";
        private DateTimePicker dtpPoDate;
        private bool settingDate;
        private TextBox tbItemSearch;
        private long searchPoId = -1;
        private Button btnAddRow, btnDeleteRow, btnManual;
        private TextBox tbPoNumber;
        private CheckBox chkAll;
        private Button btnSetApply, btnHistory, btnInvoices, btnSave;
        private ComboBox cboSetStatus;
        private DataGridView dgvItems;
        private WebView2 web;
        private Label lblPreviewNote;

        private PurchaseOrder current;                  // the file shown in the grid
        private List<PoItem> currentItems = new List<PoItem>();
        private bool currentReadOnly;
        private bool loadingGrid;
        private bool webReady;
        private readonly List<string> previewFiles = new List<string>();

        private const string ColSelect = "colSelect";
        private const string ColQty = "colQtyDone";
        private const string ColStatus = "colStatus";

        // ==================================================================
        // Layout
        // ==================================================================

        private Panel BuildOrdersPage()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = AppBack, Visible = false };

            var left = BuildLeftCard();
            var center = BuildCenterCard();
            var right = BuildPreviewCard();
            var splitLeft = new Splitter { Dock = DockStyle.Left, Width = 8, BackColor = AppBack, MinSize = 220, MinExtra = 300 };
            var splitRight = new Splitter { Dock = DockStyle.Right, Width = 8, BackColor = AppBack, MinSize = 220, MinExtra = 300 };

            // docking: the control added last is placed first
            page.Controls.Add(center);
            page.Controls.Add(splitRight);
            page.Controls.Add(right);
            page.Controls.Add(splitLeft);
            page.Controls.Add(left);
            return page;
        }

        private Panel BuildLeftCard()
        {
            var card = NewCard();
            card.Dock = DockStyle.Left;
            card.Width = 300;
            card.Padding = new Padding(12, 8, 12, 10);

            tree = new TreeView
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                Font = fontBase,
                ForeColor = TextDark,
                ItemHeight = 24,
                ShowLines = false,
                HideSelection = false,
                FullRowSelect = true,
                ShowNodeToolTips = true
            };
            tree.AfterSelect += (s, e) => TreeNodeSelected(e.Node);

            tbSearch = new TextBox { Dock = DockStyle.Top, Font = fontInput, BorderStyle = BorderStyle.FixedSingle };
            tbSearch.HandleCreated += (s, e) => SendMessage(tbSearch.Handle, 0x1501, (IntPtr)1, "Search files...");
            tbSearch.TextChanged += (s, e) => RefreshTree();
            var searchGap = new Panel { Dock = DockStyle.Top, Height = 6, BackColor = Color.White };

            var treeTitle = new Label
            {
                Dock = DockStyle.Top,
                Height = 28,
                Text = "Purchase order files",
                Font = fontSection,
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.BottomLeft
            };

            dropZone = new Panel { Dock = DockStyle.Top, Height = 92, AllowDrop = true, Cursor = Cursors.Hand, BackColor = Color.White };
            dropZone.Paint += DropZonePaint;
            dropZone.Click += (s, e) => BrowseForPdf();
            dropZone.DragEnter += (s, e) =>
            {
                if (e.Data.GetDataPresent(DataFormats.FileDrop))
                {
                    e.Effect = DragDropEffects.Copy;
                    dragOver = true;
                    dropZone.Invalidate();
                }
            };
            dropZone.DragLeave += (s, e) => { dragOver = false; dropZone.Invalidate(); };
            dropZone.DragDrop += (s, e) =>
            {
                dragOver = false;
                dropZone.Invalidate();
                var files = e.Data.GetData(DataFormats.FileDrop) as string[];
                if (files != null)
                {
                    AddPdfFiles(files);
                }
            };

            var spacer = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.White };

            cboClient = new ComboBox
            {
                Dock = DockStyle.Top,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = fontInput,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White
            };
            cboClient.SelectedIndexChanged += (s, e) => dropZone.Invalidate();

            var clientLabel = new Label
            {
                Dock = DockStyle.Top,
                Height = 24,
                Text = "CLIENT",
                Font = fontLabel,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.BottomLeft
            };

            var title = NewCardTitle("Add a purchase order");

            btnManual = NewButton("New purchase order by hand...", false);
            btnManual.Dock = DockStyle.Top;
            btnManual.Height = 30;
            btnManual.Click += (s, e) => AddManualOrder();
            tips.SetToolTip(btnManual, "Type in a purchase order that has no PDF: choose the client, the number, the date and the columns, then fill the rows.");

            cboPoYear = new ComboBox { Dock = DockStyle.Fill, DropDownStyle = ComboBoxStyle.DropDownList, Font = fontInput, FlatStyle = FlatStyle.Flat, BackColor = Color.White };
            cboPoYear.SelectedIndexChanged += (s, e) => { if (!loadingYear) RefreshTree(); };
            var yearRow = new Panel { Dock = DockStyle.Top, Height = 32, BackColor = Color.White, Padding = new Padding(0, 4, 0, 0) };
            var yearLabel = new Label { Text = "Financial year", Dock = DockStyle.Left, Width = 90, Font = fontLabel, ForeColor = TextMuted, TextAlign = ContentAlignment.MiddleLeft };
            yearRow.Controls.Add(cboPoYear);
            yearRow.Controls.Add(yearLabel);

            // top-docked: added bottom-up
            card.Controls.Add(tree);
            card.Controls.Add(yearRow);
            card.Controls.Add(searchGap);
            card.Controls.Add(tbSearch);
            card.Controls.Add(treeTitle);
            card.Controls.Add(spacer);
            card.Controls.Add(btnManual);
            card.Controls.Add(dropZone);
            card.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.White });
            card.Controls.Add(cboClient);
            card.Controls.Add(clientLabel);
            card.Controls.Add(title);
            return card;
        }

        private void DropZonePaint(object sender, PaintEventArgs e)
        {
            var g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var rect = new Rectangle(1, 1, dropZone.Width - 3, dropZone.Height - 3);
            bool ready = cboClient != null && cboClient.SelectedIndex > 0;
            var edge = dragOver ? Coral : (ready ? BlueColor : CardBorder);
            using (var fill = new SolidBrush(dragOver ? Color.FromArgb(255, 238, 234) : (ready ? BlueTint : Color.FromArgb(247, 250, 252))))
            using (var pen = new Pen(edge, 1.5F) { DashStyle = DashStyle.Dash })
            {
                g.FillRectangle(fill, rect);
                g.DrawRectangle(pen, rect);
            }
            var flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.WordBreak;
            var top = new Rectangle(8, 14, dropZone.Width - 16, 34);
            var bottom = new Rectangle(8, 48, dropZone.Width - 16, 30);
            TextRenderer.DrawText(g, ready ? "Drop the PDF here" : "Choose a client first", fontCardTitle, top, ready ? BlueColor : TextMuted, flags);
            TextRenderer.DrawText(g, ready ? "or click to browse" : "then drop the PDF here", fontBase, bottom, TextMuted, flags);
        }

        private Panel BuildCenterCard()
        {
            var card = NewCard();
            card.Dock = DockStyle.Fill;
            card.Padding = new Padding(14, 8, 14, 10);

            dgvItems = new DataGridView { Dock = DockStyle.Fill, MultiSelect = false, SelectionMode = DataGridViewSelectionMode.CellSelect, EditMode = DataGridViewEditMode.EditOnEnter };
            StyleGrid(dgvItems);
            dgvItems.CurrentCellDirtyStateChanged += (s, e) =>
            {
                if (dgvItems.IsCurrentCellDirty && dgvItems.CurrentCell is DataGridViewCheckBoxCell ||
                    dgvItems.IsCurrentCellDirty && dgvItems.CurrentCell is DataGridViewComboBoxCell)
                {
                    dgvItems.CommitEdit(DataGridViewDataErrorContexts.Commit);
                }
            };
            dgvItems.CellValidating += ItemCellValidating;
            dgvItems.CellValueChanged += ItemCellValueChanged;
            dgvItems.CellFormatting += (s, e) =>
            {
                if (e.RowIndex >= 0 && e.Value != null && dgvItems.Columns[e.ColumnIndex].Name == ColStatus)
                {
                    e.CellStyle.ForeColor = StatusColor(e.Value.ToString());
                }
            };
            dgvItems.DataError += (s, e) => { e.ThrowException = false; };

            lblEmpty = new Label
            {
                Dock = DockStyle.Fill,
                Text = "Pick a purchase order from the list on the left,\nor choose a client and drop a PDF to add one.",
                Font = fontCardTitle,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.MiddleCenter,
                BackColor = Color.White
            };

            lblSummary = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 28,
                Font = fontSection,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.BottomLeft
            };

            // two rows: Check all + "Set selected as" (a status and a Set button) on top, History and Save below
            var toolbar = new Panel { Dock = DockStyle.Top, Height = 86, BackColor = Color.White };

            var topRow = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 42, WrapContents = false, BackColor = Color.White };
            chkAll = new CheckBox { Text = "Check all", AutoSize = true, Font = fontBase, ForeColor = TextDark, Margin = new Padding(0, 8, 16, 0) };
            chkAll.CheckedChanged += (s, e) => CheckAllChanged();
            var setLabel = new Label { Text = "Set selected as:", AutoSize = true, Font = fontLabel, ForeColor = TextMuted, Margin = new Padding(0, 10, 6, 0) };
            cboSetStatus = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = fontInput,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                Width = 150,
                Margin = new Padding(0, 4, 8, 0)
            };
            cboSetStatus.Items.Add("Select status");
            foreach (var status in PoStatus.All)
            {
                cboSetStatus.Items.Add(status);
            }
            cboSetStatus.SelectedIndex = 0;
            btnSetApply = NewButton("Set", true);
            btnSetApply.Size = new Size(64, 30);
            btnSetApply.Margin = new Padding(0, 4, 0, 0);
            btnSetApply.BackColor = BlueColor;
            btnSetApply.FlatAppearance.MouseOverBackColor = ColorTranslator.FromHtml("#055583");
            btnSetApply.FlatAppearance.MouseDownBackColor = ColorTranslator.FromHtml("#055583");
            btnSetApply.Click += (s, e) => ApplyStatusToTicked();
            tips.SetToolTip(btnSetApply, "Give the status to every ticked row (Dispatched and Completed also fill the ordered quantity)");
            topRow.Controls.Add(chkAll);
            topRow.Controls.Add(setLabel);
            topRow.Controls.Add(cboSetStatus);
            topRow.Controls.Add(btnSetApply);
            tbItemSearch = new TextBox { Width = 220, Font = fontInput, BorderStyle = BorderStyle.FixedSingle, Margin = new Padding(24, 6, 0, 0) };
            tbItemSearch.HandleCreated += (s, e) => SendMessage(tbItemSearch.Handle, 0x1501, (IntPtr)1, "Search item code / description...");
            tbItemSearch.TextChanged += (s, e) => FilterItemRows();
            tips.SetToolTip(tbItemSearch, "Shows only the rows that have these words in any column (item code, description ...). Several words: all of them must be there.");
            topRow.Controls.Add(tbItemSearch);

            var bottomRow = new Panel { Dock = DockStyle.Fill, BackColor = Color.White, Padding = new Padding(0, 6, 0, 2) };
            btnHistory = NewButton("History", false);
            btnHistory.Dock = DockStyle.Left;
            btnHistory.Width = 90;
            btnHistory.Click += (s, e) => ShowHistory();
            tips.SetToolTip(btnHistory, "Every saved change of 'Quantity Completed' of this purchase order");

            btnInvoices = NewButton("Invoices", false);
            btnInvoices.Dock = DockStyle.Left;
            btnInvoices.Width = 100;
            btnInvoices.Click += (s, e) => ShowInvoices();
            tips.SetToolTip(btnInvoices, "Every invoice that has items of this purchase order (open the PDF files)");

            btnSave = new Button
            {
                Text = "Save",
                Dock = DockStyle.Right,
                Width = 110,
                Font = fontButton
            };
            StyleSaveButton(btnSave);
            btnSave.Click += (s, e) => SaveChanges();
            tips.SetToolTip(btnSave, "Save the quantities and statuses changed in the grid");

            btnAddRow = NewButton("Add row", false);
            btnAddRow.Dock = DockStyle.Left;
            btnAddRow.Width = 90;
            btnAddRow.Click += (s, e) => AddRow();
            tips.SetToolTip(btnAddRow, "Adds an empty row at the end of this purchase order; type the item in its cells");
            btnDeleteRow = NewButton("Delete row", false);
            btnDeleteRow.Dock = DockStyle.Left;
            btnDeleteRow.Width = 100;
            btnDeleteRow.Click += (s, e) => DeleteRows();
            tips.SetToolTip(btnDeleteRow, "Deletes the ticked rows (or the row you are on). A row that is in an invoice cannot be deleted");

            bottomRow.Controls.Add(btnDeleteRow);
            bottomRow.Controls.Add(new Panel { Dock = DockStyle.Left, Width = 8 });
            bottomRow.Controls.Add(btnAddRow);
            bottomRow.Controls.Add(new Panel { Dock = DockStyle.Left, Width = 8 });
            bottomRow.Controls.Add(btnInvoices);
            bottomRow.Controls.Add(new Panel { Dock = DockStyle.Left, Width = 8 });
            bottomRow.Controls.Add(btnHistory);
            bottomRow.Controls.Add(btnSave);

            toolbar.Controls.Add(bottomRow);
            toolbar.Controls.Add(topRow);

            var titleRow = new Panel { Dock = DockStyle.Top, Height = 34, BackColor = Color.White };
            lblPill = new Label
            {
                Dock = DockStyle.Right,
                Width = 110,
                Font = fontSection,
                TextAlign = ContentAlignment.MiddleCenter,
                Visible = false
            };
            lblOrderTitle = new Label
            {
                Dock = DockStyle.Fill,
                Font = fontCardTitle,
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true,
                Text = "Purchase order"
            };
            titleRow.Controls.Add(lblOrderTitle);
            titleRow.Controls.Add(lblPill);

            card.Controls.Add(dgvItems);        // Fill: added first, laid out last
            card.Controls.Add(lblEmpty);
            card.Controls.Add(lblSummary);
            card.Controls.Add(toolbar);

            // the purchase order number found in the PDF; it can be changed here
            poNumberRow = new Panel { Dock = DockStyle.Top, Height = 38, BackColor = Color.White, Visible = false };
            var poLabel = new Label { Text = "PO No.", Dock = DockStyle.Left, Width = 62, Font = fontSection, ForeColor = TextMuted, TextAlign = ContentAlignment.MiddleLeft };
            tbPoNumber = new TextBox { Font = new Font("Segoe UI", 10F), BorderStyle = BorderStyle.FixedSingle, Width = 260, Location = new Point(64, 6) };
            tbPoNumber.Leave += (s, e) => SavePoNumber();
            tbPoNumber.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    SavePoNumber();
                }
            };
            tips.SetToolTip(tbPoNumber, "The number found in the PDF - edit it if it is not right");
            var dateLabel = new Label { Text = "PO date", Location = new Point(338, 0), Width = 52, Height = 38, Font = fontSection, ForeColor = TextMuted, TextAlign = ContentAlignment.MiddleLeft };
            dtpPoDate = new DateTimePicker { Format = DateTimePickerFormat.Custom, CustomFormat = "dd-MM-yyyy", ShowCheckBox = true, Width = 130, Location = new Point(392, 7), Checked = false };
            dtpPoDate.ValueChanged += (s, e) => SavePoDate();
            dtpPoDate.Leave += (s, e) => SavePoDate();
            tips.SetToolTip(dtpPoDate, "The date of the purchase order. Tick the box to set it. The orders are listed by the financial year of this date.");
            poNumberRow.Controls.Add(tbPoNumber);
            poNumberRow.Controls.Add(dateLabel);
            poNumberRow.Controls.Add(dtpPoDate);
            poNumberRow.Controls.Add(poLabel);
            card.Controls.Add(poNumberRow);
            card.Controls.Add(titleRow);

            ShowNothing();
            return card;
        }

        private Panel BuildPreviewCard()
        {
            var card = NewCard();
            card.Dock = DockStyle.Right;
            card.Width = 380;
            card.Padding = new Padding(10, 8, 10, 10);

            web = new WebView2 { Dock = DockStyle.Fill, BackColor = Color.White };
            lblPreviewNote = new Label
            {
                Dock = DockStyle.Bottom,
                Height = 0,
                Font = fontBase,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.MiddleLeft
            };
            card.Controls.Add(web);
            card.Controls.Add(lblPreviewNote);
            card.Controls.Add(NewCardTitle("PDF preview"));
            return card;
        }

        // ==================================================================
        // Client list and folder tree
        // ==================================================================

        private void FillClientCombo()
        {
            var keep = cboClient.SelectedIndex > 0 ? cboClient.SelectedItem as string : null;
            cboClient.BeginUpdate();
            cboClient.Items.Clear();
            cboClient.Items.Add("Select client");
            foreach (var c in clients)
            {
                cboClient.Items.Add(c.Name);
            }
            cboClient.EndUpdate();
            int index = keep == null ? 0 : cboClient.Items.IndexOf(keep);
            cboClient.SelectedIndex = index < 0 ? 0 : index;
        }

        private void RefreshTree()
        {
            if (!dbReady)
            {
                return;
            }

            string selected = current != null ? current.FilePath : null;
            Dictionary<string, int[]> progress;
            try
            {
                progress = repo.GetProgressByPath();
            }
            catch
            {
                progress = new Dictionary<string, int[]>();
            }

            Dictionary<string, string> finByPath;
            try
            {
                finByPath = repo.GetFinYearByPath();
            }
            catch
            {
                finByPath = new Dictionary<string, string>();
            }
            FillPoYears(finByPath);
            string yearFilter = cboPoYear.SelectedItem as string;
            if (yearFilter == AllYearsText) yearFilter = null;

            fillingTree = true;
            tree.BeginUpdate();
            try
            {
                tree.Nodes.Clear();
                var root = tree.Nodes.Add("Purchase Order");
                root.NodeFont = fontSection;
                root.ToolTipText = RootFolder;

                if (Directory.Exists(RootFolder))
                {
                    foreach (var dir in Directory.GetDirectories(RootFolder).OrderBy(d => Path.GetFileName(d), StringComparer.CurrentCultureIgnoreCase))
                    {
                        var clientNode = root.Nodes.Add(Path.GetFileName(dir));
                        clientNode.Name = "client:" + Path.GetFileName(dir);
                        clientNode.NodeFont = fontSection;
                        AddFiles(clientNode, dir, progress, false, finByPath, yearFilter);

                        var doneDir = Path.Combine(dir, CompletedFolderName);
                        var doneNode = clientNode.Nodes.Add(CompletedFolderName);
                        doneNode.ForeColor = Success;
                        if (Directory.Exists(doneDir))
                        {
                            AddFiles(doneNode, doneDir, progress, true, finByPath, yearFilter);
                        }
                    }
                }
                AddManualNodes(root, progress, finByPath, yearFilter);
                bool searching = (tbSearch != null && tbSearch.Text.Trim().Length > 0) || yearFilter != null;
                if (searching)
                {
                    // only the clients and folders that have a matching file stay
                    foreach (TreeNode client in root.Nodes.Cast<TreeNode>().ToList())
                    {
                        foreach (TreeNode done in client.Nodes.Cast<TreeNode>().Where(n => n.Tag == null && n.Nodes.Count == 0).ToList())
                        {
                            client.Nodes.Remove(done);
                        }
                        if (client.Nodes.Count == 0)
                        {
                            root.Nodes.Remove(client);
                        }
                    }
                    root.ExpandAll();
                }
                root.Expand();
                foreach (TreeNode n in root.Nodes)
                {
                    n.Expand();
                }
                if (selected != null)
                {
                    var node = FindNode(tree.Nodes, selected);
                    if (node != null)
                    {
                        node.Parent.Expand();
                        tree.SelectedNode = node;
                    }
                }
            }
            finally
            {
                tree.EndUpdate();
                fillingTree = false;
            }
        }

        // The financial years in the dropdown (from the PO dates); the current year is chosen the first time.
        private void FillPoYears(Dictionary<string, string> finByPath)
        {
            var years = finByPath.Values.Where(v => v.Length > 0).Distinct().ToList();
            string now = FinancialYear.Of(DateTime.Today);
            if (!years.Contains(now)) years.Add(now);
            years = years.OrderByDescending(y => y, StringComparer.Ordinal).ToList();
            bool first = cboPoYear.Items.Count == 0;
            string keep = cboPoYear.SelectedItem as string;
            loadingYear = true;
            cboPoYear.Items.Clear();
            foreach (var y in years) cboPoYear.Items.Add(y);
            cboPoYear.Items.Add(AllYearsText);
            string pick = first ? (finByPath.Values.Contains(now) ? now : AllYearsText) : keep;
            int i = pick == null ? -1 : cboPoYear.Items.IndexOf(pick);
            cboPoYear.SelectedIndex = i >= 0 ? i : cboPoYear.Items.Count - 1;
            loadingYear = false;
        }

        // Makes sure the year of this order is shown in the list (otherwise the order would not be in the tree).
        private void ShowYearOf(string path)
        {
            string chosen = cboPoYear.SelectedItem as string;
            if (chosen == null || chosen == AllYearsText || path == null) return;
            try
            {
                string fy;
                if (repo.GetFinYearByPath().TryGetValue(path.ToUpperInvariant(), out fy) && fy != chosen && cboPoYear.Items.Contains(fy))
                {
                    cboPoYear.SelectedItem = fy;
                }
                else if (fy != chosen)
                {
                    cboPoYear.SelectedItem = AllYearsText;
                }
            }
            catch { }
        }

        // Purchase orders typed in by hand are in the tree too, under their client (and under Completed when finished).
        private void AddManualNodes(TreeNode root, Dictionary<string, int[]> progress, Dictionary<string, string> finByPath, string yearFilter)
        {
            string filter = tbSearch == null ? "" : tbSearch.Text.Trim();
            List<PurchaseOrder> manual;
            try { manual = repo.GetManualOrders(); }
            catch { return; }
            foreach (var po in manual.OrderByDescending(m => m.FileName, StringComparer.CurrentCultureIgnoreCase))
            {
                if (filter.Length > 0 && po.FileName.IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) < 0) continue;
                string fy;
                if (yearFilter != null && (!finByPath.TryGetValue(po.FilePath.ToUpperInvariant(), out fy) || fy != yearFilter)) continue;

                string clientName = SafeFolderName(po.ClientName);
                var clientNode = root.Nodes.Cast<TreeNode>().FirstOrDefault(n => n.Name == "client:" + clientName);
                if (clientNode == null)
                {
                    clientNode = root.Nodes.Add(clientName);
                    clientNode.Name = "client:" + clientName;
                    clientNode.NodeFont = fontSection;
                }
                TreeNode parent = clientNode;
                if (po.IsCompleted)
                {
                    parent = clientNode.Nodes.Cast<TreeNode>().FirstOrDefault(n => n.Tag == null && n.Text == CompletedFolderName);
                    if (parent == null)
                    {
                        parent = clientNode.Nodes.Add(CompletedFolderName);
                        parent.ForeColor = Success;
                    }
                }
                int[] counts;
                string text = po.FileName + " (by hand)";
                if (progress.TryGetValue(po.FilePath.ToUpperInvariant(), out counts)) text += "  (" + counts[0] + "/" + counts[1] + ")";
                var node = parent.Nodes.Add(text);
                node.Tag = po.FilePath;
                node.ToolTipText = "Typed in by hand - no PDF file";
                node.ForeColor = po.IsCompleted ? TextMuted : TextDark;
            }
        }

        private void AddFiles(TreeNode parent, string folder, Dictionary<string, int[]> progress, bool completed, Dictionary<string, string> finByPath, string yearFilter)
        {
            string filter = tbSearch == null ? "" : tbSearch.Text.Trim();
            foreach (var file in Directory.GetFiles(folder, "*.pdf").OrderByDescending(f => Path.GetFileName(f), StringComparer.CurrentCultureIgnoreCase))
            {
                string fy;
                if (yearFilter != null && (!finByPath.TryGetValue(file.ToUpperInvariant(), out fy) || fy != yearFilter))
                {
                    continue;
                }
                if (filter.Length > 0 && Path.GetFileName(file).IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) < 0)
                {
                    continue;
                }
                int[] counts;
                string text = Path.GetFileName(file);
                if (progress.TryGetValue(file.ToUpperInvariant(), out counts))
                {
                    text += "  (" + counts[0] + "/" + counts[1] + ")";
                }
                var node = parent.Nodes.Add(text);
                node.Tag = file;
                node.ToolTipText = file;
                node.ForeColor = completed ? TextMuted : TextDark;
            }
        }

        private TreeNode FindNode(TreeNodeCollection nodes, string path)
        {
            foreach (TreeNode node in nodes)
            {
                var tag = node.Tag as string;
                if (tag != null && string.Equals(tag, path, StringComparison.OrdinalIgnoreCase))
                {
                    return node;
                }
                var found = FindNode(node.Nodes, path);
                if (found != null)
                {
                    return found;
                }
            }
            return null;
        }

        // Opens a file of the folder tree (used by the dashboard as well).
        private void SelectPath(string path)
        {
            if (!dbReady)
            {
                return;
            }
            if (!ConfirmDiscard())
            {
                return;
            }
            var node = FindNode(tree.Nodes, path);
            if (node == null)
            {
                ShowYearOf(path);
                RefreshTree();
                node = FindNode(tree.Nodes, path);
            }
            if (node != null)
            {
                node.Parent.Expand();
                fillingTree = true;             // the file is loaded below, once
                tree.SelectedNode = node;
                fillingTree = false;
                LoadFile(path);
            }
        }

        private void TreeNodeSelected(TreeNode node)
        {
            if (fillingTree || node == null)
            {
                return;
            }
            var path = node.Tag as string;
            if (path != null)
            {
                if (!ConfirmDiscard())
                {
                    // stay on the file with the unsaved changes
                    fillingTree = true;
                    tree.SelectedNode = current != null ? FindNode(tree.Nodes, current.FilePath) : null;
                    fillingTree = false;
                    return;
                }
                LoadFile(path);
                return;
            }
            if (node.Name.StartsWith("client:"))
            {
                var name = node.Name.Substring(7);
                for (int i = 1; i < cboClient.Items.Count; i++)
                {
                    if (SafeFolderName((string)cboClient.Items[i]) == name)
                    {
                        cboClient.SelectedIndex = i;
                        break;
                    }
                }
            }
        }

        // ==================================================================
        // Adding PDF files
        // ==================================================================

        private void BrowseForPdf()
        {
            if (cboClient.SelectedIndex <= 0)
            {
                MessageBox.Show(this, "Choose the client first.", "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            using (var dialog = new OpenFileDialog())
            {
                dialog.Title = "Choose the purchase order PDF";
                dialog.Filter = "PDF files (*.pdf)|*.pdf";
                dialog.Multiselect = true;
                if (dialog.ShowDialog(this) == DialogResult.OK)
                {
                    AddPdfFiles(dialog.FileNames);
                }
            }
        }

        private void AddPdfFiles(string[] files)
        {
            if (!dbReady)
            {
                return;
            }
            if (cboClient.SelectedIndex <= 0)
            {
                MessageBox.Show(this, "Choose the client first, then drop the PDF.", "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            var client = clients[cboClient.SelectedIndex - 1];
            string lastAdded = null;
            foreach (var file in files)
            {
                if (!string.Equals(Path.GetExtension(file), ".pdf", StringComparison.OrdinalIgnoreCase))
                {
                    MessageBox.Show(this, Path.GetFileName(file) + " is not a PDF file and was skipped.", "Purchase Order",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    continue;
                }
                var stored = AddOnePdf(client, file);
                if (stored != null)
                {
                    lastAdded = stored;
                }
            }
            if (lastAdded != null)
            {
                RefreshTree();
                SelectPath(lastAdded);
                RefreshDashboard();
            }
        }

        // Reads the table, copies the PDF to Purchase Order\<client>, and records its items. Returns the stored path or null.
        private string AddOnePdf(Party client, string source)
        {
            // a PDF with the sheets of several purchase orders is cut into one file per purchase order
            List<PoPart> parts = null;
            try
            {
                parts = PoPdfSplitter.FindParts(source);
            }
            catch
            {
                parts = null;       // not readable here: the normal reading below shows the problem
            }
            if (parts != null && parts.Count > 1)
            {
                string list = string.Join("\n", parts.Select(p => "  " + (p.PoNumber.Length == 0 ? "(no number)" : p.PoNumber) +
                                                                  "  -  page" + (p.Pages.Count > 1 ? "s " : " ") + string.Join(", ", p.Pages)));
                var answer = MessageBox.Show(this,
                    Path.GetFileName(source) + " has " + parts.Count + " different purchase order numbers:\n\n" + list +
                    "\n\nSplit it into one file per purchase order? (Your original file is not changed.)",
                    "Purchase Order", MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
                if (answer == DialogResult.Cancel)
                {
                    return null;
                }
                if (answer == DialogResult.Yes)
                {
                    string temp = Path.Combine(Path.GetTempPath(), "JuteMacPo_" + Guid.NewGuid().ToString("N"));
                    string lastStored = null;
                    try
                    {
                        Directory.CreateDirectory(temp);
                        foreach (var part in parts)
                        {
                            string piece = Path.Combine(temp, FileNameFor(part.PoNumber, Path.GetFileNameWithoutExtension(source) + "-pages-" + part.Pages[0] + ".pdf"));
                            PoPdfSplitter.Save(source, part, piece);
                            var stored = AddOnePdfAsIs(client, piece);
                            if (stored != null)
                            {
                                lastStored = stored;
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show(this, "The PDF could not be split:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
                    }
                    finally
                    {
                        try { Directory.Delete(temp, true); } catch { }
                    }
                    return lastStored;
                }
            }
            return AddOnePdfAsIs(client, source);
        }

        private string AddOnePdfAsIs(Party client, string source)
        {
            PdfTable table;
            try
            {
                table = ReadPdf(source);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The PDF could not be read:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
            if (table == null)
            {
                return null;
            }

            string folder = ClientFolder(client.Name);
            string target;
            string poNumber = PoNumberFinder.FromPdf(source);
            try
            {
                Directory.CreateDirectory(Path.Combine(folder, CompletedFolderName));
                // the stored file is named after the purchase order number ("/" becomes "-")
                target = UniquePath(folder, FileNameFor(poNumber, Path.GetFileName(source)));
                File.Copy(source, target, false);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The PDF could not be stored:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }

            try
            {
                Register(client.Code, client.Name, target, table, poNumber);
            }
            catch (Exception ex)
            {
                try { File.Delete(target); } catch { }
                MessageBox.Show(this, "The purchase order could not be saved:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return null;
            }
            return target;
        }

        // Reads the table; when none is found, offers the plain text lines instead.
        private PdfTable ReadPdf(string path)
        {
            var table = PdfTableReader.ReadTable(path);
            if (table != null && table.Rows.Count > 0)
            {
                return PoTableCleaner.Clean(table);
            }
            var answer = MessageBox.Show(this,
                "No table could be found in " + Path.GetFileName(path) + ".\n\n" +
                "Add it anyway, with every line of text as one row?\n" +
                "(A scanned PDF, which is only a picture, cannot be read.)",
                "Purchase Order", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer != DialogResult.Yes)
            {
                return null;
            }
            table = PdfTableReader.ReadTextLines(path);
            if (table == null)
            {
                MessageBox.Show(this, "There is no text in this PDF (it may be a scanned picture), so it was not added.", "Purchase Order",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            return table;
        }

        private long Register(string clientCode, string clientName, string path, PdfTable table, string poNumber)
        {
            var po = new PurchaseOrder
            {
                ClientCode = clientCode,
                ClientName = clientName,
                FileName = Path.GetFileName(path),
                FilePath = path,
                Columns = table.Columns,
                PoNumber = poNumber ?? ""
            };
            return repo.AddPurchaseOrder(po, BuildItems(table));
        }

        // "GN/2526/01651" -> "GN-2526-01651.pdf"; the old name is kept when there is no purchase order number.
        private static string FileNameFor(string poNumber, string fallback)
        {
            string name = (poNumber ?? "").Trim().Replace('/', '-').Replace('\\', '-');
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '-');
            }
            name = name.Trim(' ', '.');
            return name.Length == 0 ? fallback : name + ".pdf";
        }

        private static string UniquePath(string folder, string fileName)
        {
            string path = Path.Combine(folder, fileName);
            string name = Path.GetFileNameWithoutExtension(fileName);
            string ext = Path.GetExtension(fileName);
            int n = 2;
            while (File.Exists(path))
            {
                path = Path.Combine(folder, name + " (" + n + ")" + ext);
                n++;
            }
            return path;
        }

        // ---- rows of the PDF table -> items ----

        private static int FindColumn(string[] columns, string pattern, int exclude)
        {
            var rx = new Regex(pattern, RegexOptions.IgnoreCase);
            for (int i = 0; i < columns.Length; i++)
            {
                if (i != exclude && rx.IsMatch(columns[i] ?? ""))
                {
                    return i;
                }
            }
            return -1;
        }

        private static List<PoItem> BuildItems(PdfTable table)
        {
            var items = new List<PoItem>();
            int rowNo = 1;
            foreach (var row in table.Rows)
            {
                var cells = new string[table.Columns.Length];
                for (int i = 0; i < cells.Length; i++)
                {
                    cells[i] = i < row.Length ? (row[i] ?? "") : "";
                }

                string label;
                double? ordered;
                Derive(table.Columns, cells, rowNo, out label, out ordered);
                items.Add(new PoItem
                {
                    RowNo = rowNo,
                    Cells = cells,
                    ItemLabel = label,
                    OrderedQty = ordered
                });
                rowNo++;
            }
            return items;
        }

        // The name shown for an item (code - first lines of the description) and the quantity ordered, from the cells of its row.
        private static void Derive(string[] columns, string[] cells, int rowNo, out string label, out double? ordered)
        {
            int codeCol = FindColumn(columns, @"^(?!.*hsn).*(part|code|item\s*no)", -1);
            int descCol = FindColumn(columns, @"(description|particular|product|material|item)", codeCol);
            int qtyCol = -1;
            for (int i = 0; i < columns.Length; i++)
            {
                var heading = columns[i] ?? "";
                if (Regex.IsMatch(heading, @"(qty|quantity|qnty)", RegexOptions.IgnoreCase) &&
                    !Regex.IsMatch(heading, @"(completed|pending|balance)", RegexOptions.IgnoreCase))
                {
                    qtyCol = i;
                    break;
                }
            }

            var parts = new List<string>();
            if (codeCol >= 0 && codeCol < cells.Length && cells[codeCol].Trim().Length > 0) parts.Add(cells[codeCol].Trim());
            if (descCol >= 0 && descCol < cells.Length && cells[descCol].Trim().Length > 0)
            {
                // a description of many lines: the first two are enough to know the item
                var lines = cells[descCol].Split('\n').Select(l => l.Trim()).Where(l => l.Length > 0).Take(2);
                parts.Add(string.Join(" ", lines));
            }
            label = string.Join(" - ", parts);
            if (label.Length == 0)
            {
                label = (cells.FirstOrDefault(c => c.Trim().Length > 0) ?? ("Row " + rowNo)).Replace('\n', ' ');
            }
            if (label.Length > 120)
            {
                label = label.Substring(0, 117) + "...";
            }
            ordered = qtyCol >= 0 && qtyCol < cells.Length ? PoRules.ParseQuantity(cells[qtyCol]) : null;
        }

        // ==================================================================
        // Showing one purchase order
        // ==================================================================

        private void ShowNothing()
        {
            current = null;
            currentItems = new List<PoItem>();
            dgvItems.Visible = false;
            lblEmpty.Visible = true;
            lblSummary.Text = "";
            lblPill.Visible = false;
            lblOrderTitle.Text = "Purchase order";
            poNumberRow.Visible = false;
            SetToolbar(false);
            ShowPreview(null);
        }

        private void SetToolbar(bool enabled)
        {
            chkAll.Enabled = enabled;
            cboSetStatus.Enabled = enabled;
            btnSetApply.Enabled = enabled;
            btnHistory.Enabled = current != null && current.Id > 0;
            btnInvoices.Enabled = current != null && current.Id > 0;
            btnSave.Enabled = enabled && HasUnsavedChanges();
            bool canEditRows = current != null && current.Id > 0 && !currentReadOnly;
            btnAddRow.Enabled = canEditRows;
            btnDeleteRow.Enabled = canEditRows && currentItems.Count > 0;
            tbItemSearch.Enabled = current != null;
        }

        // A purchase order that was typed in by hand: there is no file, only the rows.
        private void LoadManual(string path)
        {
            try
            {
                var po = repo.GetByPath(path);
                if (po == null)
                {
                    ShowNothing();
                    RefreshTree();
                    return;
                }
                current = po;
                currentItems = repo.GetItems(po.Id);
                currentReadOnly = po.IsCompleted;
                BuildItemGrid();
                ShowPreview(null);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "This purchase order could not be opened:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
                ShowNothing();
            }
        }

        private void LoadFile(string path)
        {
            if (path != null && path.StartsWith(PurchaseOrder.ManualPrefix, StringComparison.Ordinal))
            {
                LoadManual(path);
                return;
            }
            if (!File.Exists(path))
            {
                MessageBox.Show(this, "This file is no longer in the folder:\n\n" + path, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                ShowNothing();
                RefreshTree();
                return;
            }

            try
            {
                bool inCompleted = string.Equals(Path.GetFileName(Path.GetDirectoryName(path)), CompletedFolderName, StringComparison.OrdinalIgnoreCase);
                var po = repo.GetByPath(path);
                List<PoItem> items;

                if (po == null)
                {
                    // a file somebody put in the folder by hand
                    var table = ReadPdf(path);
                    if (table == null)
                    {
                        ShowNothing();
                        return;
                    }
                    string clientFolderName = Path.GetFileName(inCompleted ? Path.GetDirectoryName(Path.GetDirectoryName(path)) : Path.GetDirectoryName(path));
                    var client = clients.FirstOrDefault(c => SafeFolderName(c.Name) == clientFolderName);
                    string code = client != null ? client.Code : "";
                    string name = client != null ? client.Name : clientFolderName;

                    if (inCompleted)
                    {
                        // already finished: shown only, nothing is recorded
                        po = new PurchaseOrder { ClientCode = code, ClientName = name, FileName = Path.GetFileName(path), FilePath = path, Columns = table.Columns, Status = PoStatus.Done, PoNumber = PoNumberFinder.FromPdf(path) };
                        items = BuildItems(table);
                        foreach (var item in items)
                        {
                            item.Status = PoStatus.Completed;
                            item.QtyCompleted = item.OrderedQty ?? 0;
                        }
                    }
                    else
                    {
                        long id = Register(code, name, path, table, PoNumberFinder.FromPdf(path));
                        po = repo.GetByPath(path);
                        items = repo.GetItems(id);
                        RefreshTree();
                        RefreshDashboard();
                    }
                }
                else
                {
                    items = repo.GetItems(po.Id);
                }

                current = po;
                currentItems = items;
                currentReadOnly = po.IsCompleted || inCompleted;
                BuildItemGrid();
                ShowPreview(path);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "This purchase order could not be opened:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
                ShowNothing();
            }
        }

        private void BuildItemGrid()
        {
            loadingGrid = true;
            try
            {
                dgvItems.SuspendLayout();
                dgvItems.Rows.Clear();
                dgvItems.Columns.Clear();

                var select = new DataGridViewCheckBoxColumn
                {
                    Name = ColSelect,
                    HeaderText = "",
                    AutoSizeMode = DataGridViewAutoSizeColumnMode.None,
                    Width = 36,
                    Resizable = DataGridViewTriState.False,
                    SortMode = DataGridViewColumnSortMode.NotSortable,
                    ReadOnly = currentReadOnly
                };
                dgvItems.Columns.Add(select);

                var columns = current.Columns ?? new string[0];
                for (int i = 0; i < columns.Length; i++)
                {
                    int longest = currentItems.Count == 0 ? 8 : currentItems.Max(it => i < it.Cells.Length ? (it.Cells[i] ?? "").Length : 0);
                    float weight = Math.Max(8, Math.Min(60, longest));
                    var col = TextColumn("pdf" + i, string.IsNullOrWhiteSpace(columns[i]) ? "Column " + (i + 1) : columns[i], weight, false);
                    col.ReadOnly = currentReadOnly;            // the text can be corrected by hand when it was read wrong
                    col.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
                    dgvItems.Columns.Add(col);
                }

                var qty = new DataGridViewTextBoxColumn
                {
                    Name = ColQty,
                    HeaderText = "Quantity Completed",
                    FillWeight = 16,
                    MinimumWidth = 80,
                    ReadOnly = currentReadOnly,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };
                qty.DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
                qty.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;
                dgvItems.Columns.Add(qty);

                var status = new DataGridViewComboBoxColumn
                {
                    Name = ColStatus,
                    HeaderText = "Status",
                    FillWeight = 20,
                    MinimumWidth = 110,
                    FlatStyle = FlatStyle.Flat,
                    DisplayStyle = DataGridViewComboBoxDisplayStyle.ComboBox,
                    ReadOnly = currentReadOnly,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };
                status.Items.AddRange(PoStatus.AllShown);
                dgvItems.Columns.Add(status);

                foreach (var item in currentItems)
                {
                    var values = new List<object> { false };
                    for (int i = 0; i < columns.Length; i++)
                    {
                        values.Add(i < item.Cells.Length ? item.Cells[i] : "");
                    }
                    values.Add(FormatQty(item.QtyCompleted));
                    values.Add(item.Status);
                    int index = dgvItems.Rows.Add(values.ToArray());
                    var row = dgvItems.Rows[index];
                    row.Tag = item;
                    if (!currentReadOnly)
                    {
                        row.Cells[ColQty].Style.BackColor = EditTint;
                        row.Cells[ColStatus].Style.BackColor = EditTint;
                        if (item.Status == PoStatus.InvoiceGenerated)
                        {
                            // an invoice was made: only the payment (Invoice tab) completes it
                            row.Cells[ColQty].ReadOnly = true;
                            row.Cells[ColStatus].ReadOnly = true;
                            row.Cells[ColQty].Style.BackColor = Color.White;
                            row.Cells[ColStatus].Style.BackColor = Color.White;
                        }
                    }
                }

                chkAll.Checked = false;
                dgvItems.ResumeLayout();
            }
            finally
            {
                loadingGrid = false;
            }

            lblOrderTitle.Text = current.ClientName + "  -  " + current.FileName;
            if (searchPoId != current.Id)
            {
                searchPoId = current.Id;
                tbItemSearch.Text = "";         // a search is for the order it was typed in
            }
            if (string.IsNullOrEmpty(current.PoNumber) && current.Id > 0 && File.Exists(current.FilePath))
            {
                // an order added before the number was read: read it now
                string found = PoNumberFinder.FromPdf(current.FilePath);
                if (found.Length > 0)
                {
                    try { repo.UpdatePoNumber(current.Id, found); current.PoNumber = found; } catch { }
                }
            }
            tbPoNumber.Text = current.PoNumber ?? "";
            tbPoNumber.Enabled = current.Id > 0;
            settingDate = true;
            DateTime poDate;
            if (!string.IsNullOrEmpty(current.PoDate) && DateTime.TryParseExact(current.PoDate, "yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.None, out poDate))
            {
                dtpPoDate.Value = poDate;
                dtpPoDate.Checked = true;
            }
            else
            {
                dtpPoDate.Checked = false;
            }
            dtpPoDate.Enabled = current.Id > 0;
            settingDate = false;
            poNumberRow.Visible = true;
            lblPill.Visible = true;
            lblPill.Text = currentReadOnly ? "Completed" : "Open";
            lblPill.ForeColor = currentReadOnly ? Success : CoralDark;
            lblPill.BackColor = currentReadOnly ? Color.FromArgb(224, 242, 232) : Color.FromArgb(255, 238, 234);
            dgvItems.Visible = true;
            lblEmpty.Visible = false;
            FilterItemRows();
            SetToolbar(!currentReadOnly && currentItems.Count > 0);
            UpdateSummary();

            // an invoice may have completed the last items: the file can then be moved to Completed
            if (!currentReadOnly && current.Id > 0 && currentItems.Count > 0 && !offeringMove && repo.AllItemsCompleted(current.Id))
            {
                BeginInvoke(new Action(() =>
                {
                    if (current != null && !currentReadOnly && !offeringMove)
                    {
                        OfferMoveToCompleted();
                    }
                }));
            }
        }

        private void UpdateSummary()
        {
            if (current == null)
            {
                lblSummary.Text = "";
                return;
            }
            int done = currentItems.Count(i => PoStatus.IsFinished(i.Status));
            string text = done + " of " + currentItems.Count + " items completed (saved)";
            if (currentReadOnly)
            {
                text += "   -   This purchase order is completed and is locked for editing.";
            }
            lblSummary.Text = text;
            lblSummary.ForeColor = done == currentItems.Count && currentItems.Count > 0 ? Success : TextMuted;
            if (!currentReadOnly && HasUnsavedChanges())
            {
                lblSummary.Text = text + "   -   Unsaved changes: click Save.";
                lblSummary.ForeColor = CoralDark;
            }
        }

        // ==================================================================
        // Editing: quantity, status, check all / set selected.
        // Nothing is written until Save is clicked; the changed rows are tinted.
        // ==================================================================

        private static readonly Color EditTint = Color.FromArgb(255, 251, 232);       // editable cell
        private static readonly Color ChangedTint = Color.FromArgb(255, 232, 214);    // changed, not saved yet

        private void ItemCellValidating(object sender, DataGridViewCellValidatingEventArgs e)
        {
            if (loadingGrid || currentReadOnly || e.RowIndex < 0 || dgvItems.Columns[e.ColumnIndex].Name != ColQty)
            {
                return;
            }
            var item = dgvItems.Rows[e.RowIndex].Tag as PoItem;
            string text = Convert.ToString(e.FormattedValue) ?? "";
            if (text.Trim().Length == 0)
            {
                e.Cancel = true;
                MessageBox.Show(this, "Enter the quantity completed (0 if nothing is done yet).", "Quantity Completed", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            double value;
            if (!double.TryParse(text.Trim(), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.CurrentCulture, out value) || value < 0)
            {
                e.Cancel = true;
                MessageBox.Show(this, "Enter a number that is not negative.", "Quantity Completed", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (item != null && item.OrderedQty.HasValue && value > item.OrderedQty.Value + 1e-9)
            {
                e.Cancel = true;
                MessageBox.Show(this, "The quantity completed (" + FormatQty(value) + ") is more than the quantity ordered (" + FormatQty(item.OrderedQty.Value) + ").",
                    "Quantity Completed", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        // The item as it is now in the grid (with the edits that are not saved yet).
        private PoItem ItemInGrid(DataGridViewRow row)
        {
            var saved = (PoItem)row.Tag;
            double qty;
            if (!double.TryParse(Convert.ToString(row.Cells[ColQty].Value), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.CurrentCulture, out qty))
            {
                qty = saved.QtyCompleted;
            }
            return new PoItem
            {
                Id = saved.Id,
                OrderedQty = saved.OrderedQty,
                QtyCompleted = qty,
                Status = Convert.ToString(row.Cells[ColStatus].Value) ?? saved.Status
            };
        }

        private void ItemCellValueChanged(object sender, DataGridViewCellEventArgs e)
        {
            if (loadingGrid || currentReadOnly || e.RowIndex < 0)
            {
                return;
            }
            var row = dgvItems.Rows[e.RowIndex];
            if (!(row.Tag is PoItem))
            {
                return;
            }
            string column = dgvItems.Columns[e.ColumnIndex].Name;

            if (column == ColQty)
            {
                var working = ItemInGrid(row);
                ShowInRow(row, PoRules.ForQuantity(working, working.QtyCompleted));
            }
            else if (column == ColStatus)
            {
                var working = ItemInGrid(row);
                ShowInRow(row, PoRules.ForStatus(working, working.Status));
            }
            else if (column == ColSelect)
            {
                SyncCheckAll();
            }
            else if (column.StartsWith("pdf", StringComparison.Ordinal))
            {
                // text corrected by hand: shown tinted until it is saved
                var saved = (PoItem)row.Tag;
                int index;
                if (int.TryParse(column.Substring(3), out index))
                {
                    string was = index < saved.Cells.Length ? (saved.Cells[index] ?? "") : "";
                    string now = (Convert.ToString(row.Cells[e.ColumnIndex].Value) ?? "").Trim();
                    row.Cells[e.ColumnIndex].Style.BackColor = string.Equals(was, now, StringComparison.Ordinal) ? Color.Empty : ChangedTint;
                }
                UpdateSummary();
                btnSave.Enabled = HasUnsavedChanges();
            }
        }

        // Puts the quantity and status in the row and shows whether the row differs from what is saved.
        private void ShowInRow(DataGridViewRow row, PoItemChange change)
        {
            loadingGrid = true;
            try
            {
                row.Cells[ColQty].Value = FormatQty(change.NewQty);
                row.Cells[ColStatus].Value = change.NewStatus;
                var saved = (PoItem)row.Tag;
                bool changed = change.NewStatus != saved.Status || Math.Abs(change.NewQty - saved.QtyCompleted) > 1e-9;
                var tint = changed ? ChangedTint : EditTint;
                row.Cells[ColQty].Style.BackColor = tint;
                row.Cells[ColStatus].Style.BackColor = tint;
            }
            finally
            {
                loadingGrid = false;
            }
            dgvItems.InvalidateRow(row.Index);
            UpdateSummary();
            btnSave.Enabled = HasUnsavedChanges();
        }

        // The rows whose quantity or status differs from what is saved.
        private List<PoItemChange> PendingChanges()
        {
            var list = new List<PoItemChange>();
            if (current == null || currentReadOnly || current.Id <= 0)
            {
                return list;
            }
            foreach (DataGridViewRow row in dgvItems.Rows)
            {
                var saved = row.Tag as PoItem;
                if (saved == null)
                {
                    continue;
                }
                var now = ItemInGrid(row);
                string[] editedCells = EditedCells(row, saved);
                if (now.Status != saved.Status || Math.Abs(now.QtyCompleted - saved.QtyCompleted) > 1e-9 || editedCells != null)
                {
                    var change = new PoItemChange { ItemId = saved.Id, NewQty = now.QtyCompleted, NewStatus = now.Status };
                    if (editedCells != null)
                    {
                        string label;
                        double? ordered;
                        Derive(current.Columns ?? new string[0], editedCells, saved.RowNo, out label, out ordered);
                        change.NewCells = editedCells;
                        change.NewLabel = label;
                        change.NewOrderedQty = ordered;
                    }
                    list.Add(change);
                }
            }
            return list;
        }

        // The text cells of the row when they differ from what is saved; null when they are as saved.
        private string[] EditedCells(DataGridViewRow row, PoItem saved)
        {
            int count = (current.Columns ?? new string[0]).Length;
            var cells = new string[count];
            bool changed = false;
            for (int i = 0; i < count; i++)
            {
                cells[i] = (Convert.ToString(row.Cells["pdf" + i].Value) ?? "").Trim();
                string was = i < saved.Cells.Length ? (saved.Cells[i] ?? "") : "";
                if (!string.Equals(cells[i], was, StringComparison.Ordinal))
                {
                    changed = true;
                }
            }
            return changed ? cells : null;
        }

        private bool HasUnsavedChanges()
        {
            return PendingChanges().Count > 0;
        }

        private void CheckAllChanged()
        {
            if (loadingGrid || currentReadOnly)
            {
                return;
            }
            loadingGrid = true;
            try
            {
                foreach (DataGridViewRow row in dgvItems.Rows)
                {
                    if (row.Visible) row.Cells[ColSelect].Value = chkAll.Checked;
                }
            }
            finally
            {
                loadingGrid = false;
            }
        }

        // keeps "Check all" in step when single rows are ticked
        private void SyncCheckAll()
        {
            bool all = dgvItems.Rows.Count > 0 && dgvItems.Rows.Cast<DataGridViewRow>().All(r => Convert.ToBoolean(r.Cells[ColSelect].Value));
            if (chkAll.Checked != all)
            {
                loadingGrid = true;
                chkAll.Checked = all;
                loadingGrid = false;
            }
        }

        // Sets the status of the ticked rows in the grid (Dispatched and Completed also fill the ordered quantity). Not saved yet.
        private void ApplyStatusToTicked()
        {
            if (current == null || currentReadOnly)
            {
                return;
            }
            if (cboSetStatus.SelectedIndex <= 0)
            {
                MessageBox.Show(this, "Choose the status to set first.", "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            string status = (string)cboSetStatus.SelectedItem;
            if (!dgvItems.EndEdit())
            {
                return;
            }
            var ticked = dgvItems.Rows.Cast<DataGridViewRow>().Where(r => r.Visible && Convert.ToBoolean(r.Cells[ColSelect].Value)).ToList();
            if (ticked.Count == 0)
            {
                MessageBox.Show(this, "Tick the items first, or use 'Check all'.", "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            foreach (var row in ticked)
            {
                ShowInRow(row, PoRules.ForStatus(ItemInGrid(row), status));
            }
        }

        // ==================================================================
        // Save
        // ==================================================================

        // Writes the changed rows to the database (the history is written with them), and moves the file
        // when every item is finished. Returns false when nothing could be saved.
        private bool SaveChanges()
        {
            if (current == null || currentReadOnly)
            {
                return true;
            }
            if (!dgvItems.EndEdit())
            {
                return false;
            }
            var changes = PendingChanges();
            if (changes.Count == 0)
            {
                btnSave.Enabled = false;
                return true;
            }

            try
            {
                repo.ApplyChanges(changes);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The changes could not be saved:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return false;
            }

            loadingGrid = true;
            try
            {
                foreach (var change in changes)
                {
                    foreach (DataGridViewRow row in dgvItems.Rows)
                    {
                        var item = row.Tag as PoItem;
                        if (item != null && item.Id == change.ItemId)
                        {
                            item.QtyCompleted = change.NewQty;
                            item.Status = change.NewStatus;
                            if (change.NewCells != null)
                            {
                                item.Cells = change.NewCells;
                                item.ItemLabel = change.NewLabel ?? item.ItemLabel;
                                item.OrderedQty = change.NewOrderedQty;
                                for (int c = 0; c < change.NewCells.Length; c++)
                                {
                                    row.Cells["pdf" + c].Style.BackColor = Color.Empty;
                                }
                            }
                            row.Cells[ColQty].Style.BackColor = EditTint;
                            row.Cells[ColStatus].Style.BackColor = EditTint;
                            break;
                        }
                    }
                }
            }
            finally
            {
                loadingGrid = false;
            }
            dgvItems.Invalidate();
            UpdateSummary();
            btnSave.Enabled = false;

            if (repo.AllItemsCompleted(current.Id))
            {
                OfferMoveToCompleted();
            }
            else
            {
                RefreshTree();
                RefreshDashboard();
            }
            return true;
        }

        // Before another file is opened: asks what to do with changes that are not saved. False = stay where you are.
        private bool ConfirmDiscard()
        {
            if (current == null || currentReadOnly || !dgvItems.EndEdit())
            {
                return current == null || currentReadOnly;
            }
            if (PendingChanges().Count == 0)
            {
                return true;
            }
            var answer = MessageBox.Show(this, "Save the changes made to " + current.FileName + "?", "Unsaved changes",
                MessageBoxButtons.YesNoCancel, MessageBoxIcon.Question);
            if (answer == DialogResult.Yes)
            {
                return SaveChanges();
            }
            return answer == DialogResult.No;
        }

        // The page is being left (another menu item was clicked).
        private void AskToSaveOnLeave()
        {
            if (current == null || currentReadOnly || PendingChanges().Count == 0)
            {
                return;
            }
            var answer = MessageBox.Show(this, "Save the changes made to " + current.FileName + " before leaving?", "Unsaved changes",
                MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer == DialogResult.Yes)
            {
                SaveChanges();
            }
            else if (current != null)
            {
                BuildItemGrid();        // the changes are dropped: the saved values are shown again
            }
        }

        // ==================================================================
        // Moving a finished purchase order to Completed
        // ==================================================================

        private bool offeringMove;

        private void OfferMoveToCompleted()
        {
            offeringMove = true;
            try
            {
                OfferMoveToCompletedCore();
            }
            finally
            {
                offeringMove = false;
            }
        }

        private void OfferMoveToCompletedCore()
        {
            var answer = MessageBox.Show(this,
                "Every item of " + current.FileName + " is completed.\n\nMove the file to the Completed folder?\n" +
                "It will then be locked and can no longer be edited.",
                "Purchase order completed", MessageBoxButtons.YesNo, MessageBoxIcon.Question);
            if (answer != DialogResult.Yes)
            {
                RefreshTree();
                RefreshDashboard();
                return;
            }

            string source = current.FilePath;
            string newPath = source;
            try
            {
                if (File.Exists(source))
                {
                    string doneFolder = Path.Combine(Path.GetDirectoryName(source), CompletedFolderName);
                    Directory.CreateDirectory(doneFolder);
                    newPath = UniquePath(doneFolder, Path.GetFileName(source));
                    File.Move(source, newPath);
                    File.SetAttributes(newPath, File.GetAttributes(newPath) | FileAttributes.ReadOnly);
                }
                repo.MarkCompleted(current.Id, newPath);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The file could not be moved, so the purchase order stays open:\n\n" + ex.Message, "Purchase Order",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                RefreshTree();
                RefreshDashboard();
                return;
            }

            current = null;
            RefreshTree();
            SelectPath(newPath);
            RefreshDashboard();
        }

        // ==================================================================
        // History
        // ==================================================================

        private void ShowHistory()
        {
            if (current == null || current.Id <= 0)
            {
                return;
            }
            try
            {
                using (var dialog = new PoHistoryDialog(current, repo.GetHistory(current.Id)))
                {
                    dialog.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The history could not be loaded:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // The PDF is named after its purchase order number. Nothing is renamed when the number is empty, the file is
        // missing, or a file with that name is already there.
        private void RenameFileAfterNumber()
        {
            if (current == null || current.Id <= 0 || string.IsNullOrWhiteSpace(current.PoNumber) || !File.Exists(current.FilePath))
            {
                return;
            }
            string wanted = FileNameFor(current.PoNumber, Path.GetFileName(current.FilePath));
            if (string.Equals(wanted, Path.GetFileName(current.FilePath), StringComparison.OrdinalIgnoreCase))
            {
                return;
            }
            string target = Path.Combine(Path.GetDirectoryName(current.FilePath), wanted);
            if (File.Exists(target))
            {
                MessageBox.Show(this, "The number is saved, but the file was not renamed: a file named " + wanted + " is already in the folder.",
                    "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try
            {
                File.Move(current.FilePath, target);
                repo.UpdateFile(current.Id, target, wanted);
                current.FilePath = target;
                current.FileName = wanted;
                lblOrderTitle.Text = current.ClientName + "  -  " + current.FileName;
                RefreshTree();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The number is saved, but the file could not be renamed (is it open?):\n\n" + ex.Message,
                    "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        // Saves the purchase order number when it was changed (when the box is left or Enter is pressed).
        private void SavePoNumber()
        {
            if (current == null || current.Id <= 0)
            {
                return;
            }
            string text = tbPoNumber.Text.Trim();
            if (string.Equals(text, current.PoNumber ?? "", StringComparison.Ordinal))
            {
                return;
            }
            try
            {
                repo.UpdatePoNumber(current.Id, text);
                current.PoNumber = text;
                tbPoNumber.Text = text;
                if (current.IsManual)
                {
                    string name = ManualName(text);
                    repo.UpdateFile(current.Id, current.FilePath, name);
                    current.FileName = name;
                    lblOrderTitle.Text = current.ClientName + "  -  " + current.FileName;
                    RefreshTree();
                    RefreshDashboard();
                }
                else
                {
                    RenameFileAfterNumber();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The purchase order number could not be saved:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // The PO date was changed in the box: saved at once. The orders are listed by its financial year.
        private void SavePoDate()
        {
            if (settingDate || current == null || current.Id <= 0) return;
            string value = dtpPoDate.Checked ? dtpPoDate.Value.ToString("yyyy-MM-dd", System.Globalization.CultureInfo.InvariantCulture) : "";
            if (value == (current.PoDate ?? "")) return;
            try
            {
                repo.UpdatePoDate(current.Id, value);
                current.PoDate = value;
                ShowYearOf(current.FilePath);
                RefreshTree();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The date could not be saved:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // ==================================================================
        // Search, add rows, delete rows, new order by hand
        // ==================================================================

        // Shows only the rows that have every typed word in some column (item code, description ...).
        private void FilterItemRows()
        {
            if (dgvItems == null || tbItemSearch == null || dgvItems.Rows.Count == 0) return;
            var words = tbItemSearch.Text.Split(new[] { ' ', '\t' }, StringSplitOptions.RemoveEmptyEntries);
            int columns = current == null ? 0 : (current.Columns ?? new string[0]).Length;
            dgvItems.EndEdit();
            dgvItems.CurrentCell = null;
            foreach (DataGridViewRow row in dgvItems.Rows)
            {
                bool show = true;
                if (words.Length > 0)
                {
                    var sb = new System.Text.StringBuilder();
                    for (int i = 0; i < columns; i++)
                    {
                        sb.Append(Convert.ToString(row.Cells["pdf" + i].Value)).Append(' ');
                    }
                    string text = sb.ToString();
                    show = words.All(w => text.IndexOf(w, StringComparison.CurrentCultureIgnoreCase) >= 0);
                }
                if (row.Visible != show) row.Visible = show;
            }
            if (lblSummary != null && words.Length > 0)
            {
                int shown = dgvItems.Rows.Cast<DataGridViewRow>().Count(r => r.Visible);
                lblSummary.Text = shown + " of " + dgvItems.Rows.Count + " rows match the search";
            }
            else if (current != null)
            {
                UpdateSummary();
            }
        }

        private void ReloadItems()
        {
            currentItems = repo.GetItems(current.Id);
            BuildItemGrid();
            RefreshTree();
            RefreshDashboard();
        }

        private void AddRow()
        {
            if (current == null || currentReadOnly || current.Id <= 0) return;
            if ((current.Columns ?? new string[0]).Length == 0)
            {
                MessageBox.Show(this, "This purchase order has no columns to type in.", "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (!SaveChanges()) return;
            try
            {
                repo.AddItem(current.Id, current.Columns.Length);
                tbItemSearch.Text = "";
                ReloadItems();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The row could not be added:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            int last = dgvItems.Rows.Count - 1;
            if (last >= 0 && current.Columns.Length > 0)
            {
                dgvItems.CurrentCell = dgvItems.Rows[last].Cells["pdf0"];
                dgvItems.FirstDisplayedScrollingRowIndex = last;
            }
        }

        private void DeleteRows()
        {
            if (current == null || currentReadOnly || current.Id <= 0) return;
            if (!dgvItems.EndEdit()) return;
            var rows = dgvItems.Rows.Cast<DataGridViewRow>().Where(r => r.Visible && Convert.ToBoolean(r.Cells[ColSelect].Value)).ToList();
            if (rows.Count == 0 && dgvItems.CurrentRow != null) rows.Add(dgvItems.CurrentRow);
            var ids = rows.Select(r => r.Tag as PoItem).Where(i => i != null).Select(i => i.Id).ToList();
            if (ids.Count == 0)
            {
                MessageBox.Show(this, "Tick the rows to delete (or click a row).", "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            if (MessageBox.Show(this, "Delete " + ids.Count + (ids.Count == 1 ? " row" : " rows") + " from this purchase order?\nThis cannot be undone.",
                "Delete rows", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes) return;
            if (!SaveChanges()) return;
            try
            {
                string refused = repo.DeleteItems(ids);
                ReloadItems();
                if (refused != null) MessageBox.Show(this, refused, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The rows could not be deleted:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // "GN/2526/01651" -> "GN-2526-01651"
        private static string ManualName(string poNumber)
        {
            string name = (poNumber ?? "").Trim();
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '-');
            name = name.Trim(' ', '.');
            return name.Length == 0 ? "PO " + DateTime.Now.ToString("yyyyMMdd-HHmm", System.Globalization.CultureInfo.InvariantCulture) : name;
        }

        private void AddManualOrder()
        {
            if (!dbReady) return;
            if (!ConfirmDiscard()) return;
            using (var dialog = new PoManualDialog(clients, cboClient.SelectedIndex > 0 ? cboClient.SelectedItem as string : null))
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                var client = dialog.Client;
                var po = new PurchaseOrder
                {
                    ClientCode = client.Code,
                    ClientName = client.Name,
                    FileName = ManualName(dialog.PoNumber),
                    FilePath = PurchaseOrder.ManualPrefix + Guid.NewGuid().ToString("N"),
                    Columns = dialog.Columns,
                    PoNumber = dialog.PoNumber,
                    PoDate = dialog.PoDate
                };
                var items = new List<PoItem>();
                for (int r = 1; r <= dialog.RowCount; r++)
                {
                    var cells = new string[po.Columns.Length];
                    for (int i = 0; i < cells.Length; i++) cells[i] = "";
                    items.Add(new PoItem { RowNo = r, Cells = cells, ItemLabel = "Row " + r });
                }
                try
                {
                    repo.AddPurchaseOrder(po, items);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "The purchase order could not be saved:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                tbSearch.Text = "";
                ShowYearOf(po.FilePath);
                RefreshTree();
                RefreshDashboard();
                SelectPath(po.FilePath);
            }
        }

        // ==================================================================
        // Invoices of the purchase order
        // ==================================================================

        private void ShowInvoices()
        {
            if (current == null || current.Id <= 0)
            {
                return;
            }
            try
            {
                var invoiceRepo = new InvoiceRepository();
                invoiceRepo.EnsureDatabase();
                using (var dialog = new PoInvoicesDialog(current, invoiceRepo.GetInvoicesForPo(current.Id)))
                {
                    dialog.ShowDialog(this);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The invoices could not be loaded:\n\n" + ex.Message, "Purchase Order", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // ==================================================================
        // PDF preview (a temporary copy is shown, so the stored file is never locked)
        // ==================================================================

        private async void ShowPreview(string path)
        {
            // the page is built left to right: the first call (from the centre card) comes before the preview exists
            if (web == null || lblPreviewNote == null)
            {
                return;
            }
            try
            {
                if (!webReady)
                {
                    await web.EnsureCoreWebView2Async(null);
                    webReady = true;
                }
                if (path == null || !File.Exists(path))
                {
                    web.CoreWebView2.Navigate("about:blank");
                    return;
                }
                string folder = Path.Combine(Path.GetTempPath(), "JuteMac_PO");
                Directory.CreateDirectory(folder);
                string copy = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".pdf");
                File.Copy(path, copy, true);
                File.SetAttributes(copy, FileAttributes.Normal);
                previewFiles.Add(copy);
                web.CoreWebView2.Navigate(new Uri(copy).AbsoluteUri);
                lblPreviewNote.Height = 0;
            }
            catch (Exception ex)
            {
                lblPreviewNote.Height = 40;
                lblPreviewNote.Text = "The preview is not available: " + ex.Message;
            }
        }

        private void DeletePreviewFiles()
        {
            foreach (var file in previewFiles)
            {
                try { File.Delete(file); } catch { }
            }
            previewFiles.Clear();
        }
    }
}
