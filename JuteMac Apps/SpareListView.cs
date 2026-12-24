using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Spare List" page: item entry form on top, Item Code / Part No. / Item Name filters
    // and the full-width item grid below it. Everything is stored in SQLite through SpareListRepository.
    // The page is built in code (no designer file) in the same style as the rest of the dashboard.
    public class SpareListView : UserControl
    {
        // ---- Palette (same colours as Form1.Theme.cs) ----------------------
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color CoralDark = ColorTranslator.FromHtml("#E8644C");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color BlueTint = ColorTranslator.FromHtml("#E4F0F7");
        private static readonly Color AppBack = ColorTranslator.FromHtml("#F2F5F8");
        private static readonly Color CardBorder = ColorTranslator.FromHtml("#DDE5EC");
        private static readonly Color RowLine = ColorTranslator.FromHtml("#EAF0F4");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");
        private static readonly Color LockedBack = ColorTranslator.FromHtml("#EDF1F5");
        private static readonly Color Success = ColorTranslator.FromHtml("#2E8B57");

        private readonly Font fontBase = new Font("Segoe UI", 9F);
        private readonly Font fontInput = new Font("Segoe UI", 10F);
        private readonly Font fontInputBold = new Font("Segoe UI Semibold", 10F);
        private readonly Font fontLabel = new Font("Segoe UI Semibold", 8.5F);
        private readonly Font fontSection = new Font("Segoe UI Semibold", 9F);
        private readonly Font fontHeader = new Font("Segoe UI Semibold", 8.5F);
        private readonly Font fontCardTitle = new Font("Segoe UI Semibold", 11F);
        private readonly Font fontButton = new Font("Segoe UI Semibold", 9.5F);
        private readonly Font fontGrid = new Font("Segoe UI", 9F);
        private readonly Font fontGridBold = new Font("Segoe UI Semibold", 9F);

        private const string AllAssemblies = "All assemblies";
        private const string GroupRawMaterial = "Raw Material";
        private const string GroupProcessCost = "Process Cost";
        private const string ProcessColumnPrefix = "colP_";

        private static readonly CultureInfo Indian = new CultureInfo("hi-IN");

        private readonly SpareListRepository repo = new SpareListRepository();
        private readonly System.Windows.Forms.Timer filterTimer = new System.Windows.Forms.Timer { Interval = 250 };
        private readonly ToolTip tips = new ToolTip();

        // Filters and grid
        private TextBox tbFilterCode, tbFilterPart, tbFilterName;
        private ComboBox cbFilterAssembly;       // drop-down of the assembly names that exist in the category
        private Button btnClearFilters, btnExport;
        private Label lblGridTitle;
        private BufferedGrid dgv;

        // Entry form
        private Panel formCard, formHeader;
        private TableLayoutPanel tlpGroups;
        private FlowLayoutPanel flowItem, flowRaw, flowProcess, flowPrice;
        private Label lblFormTitle, lblMode, lblStatus;
        private TextBox tbItemCode, tbAssembly, tbPartNo, tbItemName, tbQty, tbSpec;
        private ComboBox cbMaterial;
        private Button btnAddMaterial;
        private TextBox tbRatePerKg, tbWeight, tbProfit;
        private TextBox tbRawRate, tbTotalProcess, tbActualCost, tbSelling;   // calculated, read-only
        private Button btnAdd, btnUpdate, btnDelete, btnClear;

        // Process types currently shown (one input and one grid column each)
        private List<LookupItem> processTypes = new List<LookupItem>();
        private readonly Dictionary<long, TextBox> processBoxes = new Dictionary<long, TextBox>();
        private List<LookupItem> materials = new List<LookupItem>();
        private List<SpareItem> shownItems = new List<SpareItem>();    // what the grid shows now (used by the export)

        // State
        private long currentId;              // 0 = a new item is being entered
        private string savedSnapshot = "";
        private long categoryId;             // the category whose spare list is shown (0 = none chosen yet)
        private string categoryName = "";
        private bool suppressFilter;         // true while the filter boxes are changed by code
        private bool loading;                // true while the grid is refilled by code
        private bool dbReady;
        private bool errorShown;

        public SpareListView()
        {
            Dock = DockStyle.Fill;
            BackColor = AppBack;
            Font = fontBase;
            DoubleBuffered = true;

            BuildUi();
            RebuildProcessFields(new List<LookupItem>());
            BuildGridColumns();

            filterTimer.Tick += (s, e) =>
            {
                filterTimer.Stop();
                Reload(currentId);
            };
            ClearForm();
            formCard.Enabled = false;       // enabled once a category is chosen (see SetCategory)
            btnExport.Enabled = false;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                filterTimer.Dispose();
                tips.Dispose();
            }
            base.Dispose(disposing);
        }

        // Loads the data every time the page is shown.
        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (!Visible || DesignMode)
            {
                return;
            }
            if (!dbReady)
            {
                try
                {
                    repo.EnsureDatabase();
                    dbReady = true;
                }
                catch (Exception ex)
                {
                    ShowDatabaseError(ex);
                    return;
                }
            }
            try
            {
                LoadLookups();
            }
            catch (Exception ex)
            {
                ShowDatabaseError(ex);
                return;
            }
            Reload(currentId);
        }

        // ==================================================================
        // Layout
        // ==================================================================

        private void BuildUi()
        {
            var gridCard = BuildGridCard();
            var spacer = new Panel { Dock = DockStyle.Top, Height = 10, BackColor = AppBack };
            formCard = BuildFormCard();

            // The control added last is laid out first: form on top, then the gap, then the grid fills the rest.
            Controls.Add(gridCard);
            Controls.Add(spacer);
            Controls.Add(formCard);
        }

        private Panel NewCard()
        {
            var card = new Panel { BackColor = Color.White };
            card.Paint += (s, e) =>
            {
                using (var pen = new Pen(CardBorder))
                {
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
                }
            };
            card.Resize += (s, e) => card.Invalidate();
            return card;
        }

        private Label NewLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                Font = fontLabel,
                ForeColor = TextMuted,
                Margin = new Padding(0, 4, 8, 2)
            };
        }

        private TextBox NewInput()
        {
            return new TextBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                Font = fontInput,
                BackColor = Color.White,
                ForeColor = TextDark
            };
        }

        private TextBox NewNumberInput()
        {
            var tb = NewInput();
            tb.TextAlign = HorizontalAlignment.Right;
            return tb;
        }

        private TextBox NewCalculatedInput(bool bold)
        {
            return new TextBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                Font = bold ? fontInputBold : fontInput,
                BackColor = LockedBack,
                ForeColor = bold ? BlueColor : TextDark,
                ReadOnly = true,
                TabStop = false,
                TextAlign = HorizontalAlignment.Right
            };
        }

        private Button NewButton(string text, bool primary)
        {
            var b = new Button
            {
                Text = text,
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Flat,
                Font = fontButton,
                Cursor = Cursors.Hand
            };
            if (primary)
            {
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = CoralDark;
                b.FlatAppearance.MouseDownBackColor = CoralDark;
                b.BackColor = Coral;
                b.ForeColor = Color.White;
            }
            else
            {
                b.FlatAppearance.BorderSize = 1;
                b.FlatAppearance.BorderColor = BlueColor;
                b.FlatAppearance.MouseOverBackColor = BlueTint;
                b.FlatAppearance.MouseDownBackColor = BlueTint;
                b.BackColor = Color.White;
                b.ForeColor = BlueColor;
            }
            return b;
        }

        // A label above an input, in a fixed-size panel so the fields line up in rows.
        private Panel MakeField(string label, Control input, int width)
        {
            var panel = new Panel { Size = new Size(width, 54), Margin = new Padding(0, 0, 10, 2), BackColor = Color.White };
            var lbl = new Label
            {
                Text = label,
                Dock = DockStyle.Top,
                Height = 20,
                Font = fontLabel,
                ForeColor = TextMuted,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.BottomLeft
            };
            input.Dock = DockStyle.Top;
            input.Margin = new Padding(0);
            panel.Controls.Add(input);      // added first so the label above it is laid out first
            panel.Controls.Add(lbl);
            tips.SetToolTip(lbl, label);
            return panel;
        }

        // ---- Grid card (filters + grid) --------------------------------------

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        private Panel BuildGridCard()
        {
            var card = NewCard();
            card.Dock = DockStyle.Fill;
            card.Padding = new Padding(12, 6, 12, 12);

            var bar = new Panel { Dock = DockStyle.Top, Height = 40, BackColor = Color.White };
            var filters = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                WrapContents = false,
                BackColor = Color.White
            };

            lblGridTitle = new Label
            {
                AutoSize = true,
                Font = fontCardTitle,
                ForeColor = BlueColor,
                Margin = new Padding(0, 7, 18, 0),
                Text = "Spare List"
            };
            filters.Controls.Add(lblGridTitle);
            filters.Controls.Add(new Label
            {
                Text = "Filter by",
                AutoSize = true,
                Font = fontLabel,
                ForeColor = TextMuted,
                Margin = new Padding(0, 12, 6, 0)
            });

            cbFilterAssembly = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = fontInput,
                ForeColor = TextDark,
                FlatStyle = FlatStyle.Standard,
                Width = 165,
                DropDownWidth = 280,
                Margin = new Padding(0, 6, 10, 0)
            };
            cbFilterAssembly.Items.Add(AllAssemblies);
            cbFilterAssembly.SelectedIndex = 0;
            cbFilterAssembly.SelectedIndexChanged += (s, e) =>
            {
                if (suppressFilter)
                {
                    return;
                }
                filterTimer.Stop();
                filterTimer.Start();
            };
            tips.SetToolTip(cbFilterAssembly, "Show one assembly only");
            filters.Controls.Add(cbFilterAssembly);
            tbFilterCode = AddFilter(filters, "Item Code", 105);
            tbFilterPart = AddFilter(filters, "Part No.", 105);
            tbFilterName = AddFilter(filters, "Item Name", 150);

            btnClearFilters = NewButton("Clear filters", false);
            btnClearFilters.Size = new Size(100, 27);
            btnClearFilters.Margin = new Padding(0, 6, 0, 0);
            btnClearFilters.Click += (s, e) =>
            {
                cbFilterAssembly.SelectedIndex = 0;
                tbFilterCode.Clear();
                tbFilterPart.Clear();
                tbFilterName.Clear();
            };
            filters.Controls.Add(btnClearFilters);

            // Export button on the right
            var exportHost = new Panel { Dock = DockStyle.Right, Width = 150, Padding = new Padding(8, 6, 0, 7), BackColor = Color.White };
            btnExport = NewButton("Export to Excel", true);
            btnExport.Dock = DockStyle.Fill;
            btnExport.Click += (s, e) => ExportToExcel();
            tips.SetToolTip(btnExport, "Export the items shown in the grid to Excel, one sheet per assembly name");
            exportHost.Controls.Add(btnExport);

            bar.Controls.Add(filters);       // added first, so the export button on the right is laid out first
            bar.Controls.Add(exportHost);

            dgv = new BufferedGrid
            {
                Dock = DockStyle.Fill,
                AutoGenerateColumns = false,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                AllowUserToResizeColumns = false,
                AllowUserToOrderColumns = false,
                ReadOnly = true,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                RowHeadersVisible = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,    // the columns share the whole width
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,      // rows grow to show all the wrapped text
                ScrollBars = ScrollBars.Both
            };
            StyleGrid();
            dgv.SelectionChanged += Grid_SelectionChanged;
            dgv.CellPainting += Grid_CellPainting;
            dgv.ColumnWidthChanged += (s, e) => dgv.Invalidate();
            dgv.Scroll += (s, e) => dgv.Invalidate();

            card.Controls.Add(dgv);
            card.Controls.Add(bar);
            return card;
        }

        // A filter box with the column name shown inside it while it is empty.
        private TextBox AddFilter(FlowLayoutPanel bar, string cue, int width)
        {
            var tb = NewInput();
            tb.Width = width;
            tb.Margin = new Padding(0, 6, 10, 0);
            tb.HandleCreated += (s, e) => SendMessage(tb.Handle, 0x1501, (IntPtr)1, cue);   // EM_SETCUEBANNER
            tips.SetToolTip(tb, "Filter by " + cue);
            tb.TextChanged += (s, e) =>
            {
                if (suppressFilter)
                {
                    return;
                }
                // Wait a moment after the last keystroke before searching.
                filterTimer.Stop();
                filterTimer.Start();
            };
            bar.Controls.Add(tb);
            return tb;
        }

        private void StyleGrid()
        {
            dgv.BorderStyle = BorderStyle.None;
            dgv.BackgroundColor = Color.White;
            dgv.EnableHeadersVisualStyles = false;

            dgv.ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None;
            dgv.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
            dgv.ColumnHeadersHeight = 56;           // two tiers: group name on top, column name below
            var header = dgv.ColumnHeadersDefaultCellStyle;
            header.BackColor = BlueColor;
            header.ForeColor = Color.White;
            header.SelectionBackColor = BlueColor;
            header.SelectionForeColor = Color.White;
            header.Font = fontHeader;
            header.Alignment = DataGridViewContentAlignment.MiddleCenter;
            header.WrapMode = DataGridViewTriState.True;

            dgv.CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal;
            dgv.GridColor = RowLine;
            dgv.RowTemplate.Height = 26;
            dgv.RowTemplate.MinimumHeight = 26;
            var cells = dgv.DefaultCellStyle;
            cells.BackColor = Color.White;
            cells.ForeColor = TextDark;
            cells.Font = fontGrid;
            cells.SelectionBackColor = BlueTint;
            cells.SelectionForeColor = TextDark;
            cells.Padding = new Padding(3, 2, 3, 2);

            var alt = dgv.AlternatingRowsDefaultCellStyle;
            alt.BackColor = Color.FromArgb(247, 250, 252);
            alt.SelectionBackColor = BlueTint;
            alt.SelectionForeColor = TextDark;
        }

        // Builds the grid columns: the fixed ones plus one cost column per process type.
        private void BuildGridColumns()
        {
            dgv.Columns.Clear();

            AddColumn("colSl", "Sl. No.", (i, n) => n, 36, true, null);
            AddColumn("colItemCode", "Item Code", (i, n) => i.ItemCode, 66, false, null);
            AddColumn("colAssembly", "Assembly Name", (i, n) => i.AssemblyName, 84, false, null);
            AddColumn("colPartNo", "Part No.", (i, n) => i.PartNo, 70, false, null);
            AddColumn("colItemName", "Item Name", (i, n) => i.ItemName, 110, false, null);
            AddColumn("colQty", "Qty", (i, n) => i.Qty, 36, true, null);
            AddColumn("colMaterial", "Material", (i, n) => i.Material, 62, false, null);

            // Raw Material group
            AddColumn("colSpec", "Specification", (i, n) => i.Specification, 90, false, null);
            AddColumn("colRatePerKg", "Rate / kg", (i, n) => i.RatePerKg, 64, true, "N2");
            AddColumn("colWeight", "Weight", (i, n) => i.Weight, 58, true, "N3");
            AddColumn("colRawRate", "Rate", (i, n) => i.RawRate, 72, true, "N2");

            // Process Cost group: one column per process type, blank when there is no cost
            foreach (var type in processTypes)
            {
                var id = type.Id;
                AddColumn(ProcessColumnPrefix + id.ToString(CultureInfo.InvariantCulture), type.Name,
                    (i, n) =>
                    {
                        var cost = i.GetProcessCost(id);
                        return cost == 0 ? null : (object)cost;
                    }, 66, true, "N2");
            }

            AddColumn("colTotalProcess", "Total Process Cost", (i, n) => i.TotalProcess, 74, true, "N2");
            AddColumn("colActualCost", "Actual Cost", (i, n) => i.ActualCost, 74, true, "N2");
            AddColumn("colProfit", "Profit %", (i, n) => i.ProfitPercent, 50, true, "N2");
            AddColumn("colSelling", "Selling Price", (i, n) => i.SellingPrice, 82, true, "N2");

            dgv.Columns["colSelling"].DefaultCellStyle.Font = fontGridBold;
        }

        private void AddColumn(string name, string header, Func<SpareItem, int, object> value,
                               float weight, bool numeric, string format)
        {
            var col = new DataGridViewTextBoxColumn
            {
                Name = name,
                HeaderText = header,
                FillWeight = weight,
                MinimumWidth = 34,
                ReadOnly = true,
                SortMode = DataGridViewColumnSortMode.NotSortable,
                Tag = value
            };
            // Text wraps onto more lines so the whole content shows; numbers stay on one line.
            col.DefaultCellStyle.WrapMode = numeric ? DataGridViewTriState.False : DataGridViewTriState.True;
            if (numeric)
            {
                col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            }
            else
            {
                col.DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopLeft;
            }
            if (format != null)
            {
                col.DefaultCellStyle.Format = format;
                col.DefaultCellStyle.FormatProvider = Indian;
            }
            dgv.Columns.Add(col);
        }

        // Which header group a column belongs to (null = it spans both header tiers).
        private static string GroupOf(string columnName)
        {
            switch (columnName)
            {
                case "colSpec":
                case "colRatePerKg":
                case "colWeight":
                case "colRawRate":
                    return GroupRawMaterial;
            }
            return columnName.StartsWith(ProcessColumnPrefix, StringComparison.Ordinal) ? GroupProcessCost : null;
        }

        // Draws the two-tier header: "Raw Material" and "Process Cost" are centred over their columns.
        private void Grid_CellPainting(object sender, DataGridViewCellPaintingEventArgs e)
        {
            if (e.RowIndex != -1 || e.ColumnIndex < 0)
            {
                return;
            }
            e.Handled = true;

            var g = e.Graphics;
            var bounds = e.CellBounds;
            var column = dgv.Columns[e.ColumnIndex];
            var group = GroupOf(column.Name);
            int half = bounds.Height / 2;

            using (var back = new SolidBrush(BlueColor))
            using (var line = new Pen(Color.FromArgb(120, 255, 255, 255)))
            {
                g.FillRectangle(back, bounds);
                var flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter |
                            TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding;

                if (group == null)
                {
                    // spans both tiers
                    var textRect = Rectangle.Inflate(bounds, -3, -2);
                    TextRenderer.DrawText(g, column.HeaderText, fontHeader, textRect, Color.White, flags);
                    g.DrawLine(line, bounds.Right - 1, bounds.Top + 4, bounds.Right - 1, bounds.Bottom - 4);
                    return;
                }

                // Position of this column inside its group, to centre the group name over all of them.
                int groupLeft = bounds.Left;
                int groupWidth = 0;
                bool first = true, last = true;
                foreach (DataGridViewColumn other in dgv.Columns)
                {
                    if (!other.Visible || GroupOf(other.Name) != group)
                    {
                        continue;
                    }
                    groupWidth += other.Width;
                    if (other.Index < column.Index)
                    {
                        groupLeft -= other.Width;
                        first = false;
                    }
                    else if (other.Index > column.Index)
                    {
                        last = false;
                    }
                }

                // upper tier: the group name, clipped to this cell
                var state = g.Save();
                g.SetClip(new Rectangle(bounds.Left, bounds.Top, bounds.Width, half), CombineMode.Intersect);
                var groupRect = new Rectangle(groupLeft, bounds.Top, groupWidth, half);
                TextRenderer.DrawText(g, group, fontHeader, groupRect, Color.White,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                g.Restore(state);

                // line between the tiers and the separators
                g.DrawLine(line, bounds.Left + (first ? 3 : 0), bounds.Top + half, bounds.Right - (last ? 4 : 0), bounds.Top + half);
                if (first)
                {
                    g.DrawLine(line, bounds.Left, bounds.Top + 4, bounds.Left, bounds.Bottom - 4);
                }
                if (last)
                {
                    g.DrawLine(line, bounds.Right - 1, bounds.Top + 4, bounds.Right - 1, bounds.Bottom - 4);
                }
                else
                {
                    g.DrawLine(line, bounds.Right - 1, bounds.Top + half + 3, bounds.Right - 1, bounds.Bottom - 4);
                }

                // lower tier: the column name
                var lowerRect = new Rectangle(bounds.Left + 1, bounds.Top + half, bounds.Width - 2, bounds.Height - half);
                TextRenderer.DrawText(g, column.HeaderText, fontHeader, lowerRect, Color.White, flags);
            }
        }

        // ---- Entry form ----------------------------------------------------

        private Panel BuildFormCard()
        {
            var card = NewCard();
            card.Dock = DockStyle.Top;
            card.Padding = new Padding(14, 6, 14, 6);

            // Header: title, mode, status and the action buttons on one line
            formHeader = new Panel { Dock = DockStyle.Top, Height = 42, BackColor = Color.White };
            lblFormTitle = new Label
            {
                Dock = DockStyle.Left,
                Width = 118,
                Font = fontCardTitle,
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = "Item details"
            };
            lblMode = new Label
            {
                Dock = DockStyle.Left,
                Width = 230,
                Font = fontSection,
                ForeColor = CoralDark,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true
            };
            lblStatus = new Label
            {
                Dock = DockStyle.Fill,
                Font = fontBase,
                ForeColor = Success,
                TextAlign = ContentAlignment.MiddleLeft,
                AutoEllipsis = true
            };

            var buttons = new FlowLayoutPanel
            {
                Dock = DockStyle.Right,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = false,
                BackColor = Color.White,
                Padding = new Padding(0, 3, 0, 0)
            };
            btnAdd = NewButton("Add item", true);
            btnUpdate = NewButton("Update", false);
            btnDelete = NewButton("Delete", false);
            btnClear = NewButton("Clear form", false);
            btnAdd.Width = 100;
            btnUpdate.Width = 88;
            btnDelete.Width = 80;
            btnClear.Width = 94;
            btnDelete.ForeColor = CoralDark;
            btnDelete.FlatAppearance.BorderColor = CoralDark;
            btnDelete.FlatAppearance.MouseOverBackColor = Color.FromArgb(255, 239, 235);
            btnDelete.FlatAppearance.MouseDownBackColor = Color.FromArgb(255, 239, 235);
            foreach (var b in new[] { btnAdd, btnUpdate, btnDelete, btnClear })
            {
                b.Height = 34;
                b.Margin = new Padding(6, 0, 0, 0);
                buttons.Controls.Add(b);
            }
            btnAdd.Click += (s, e) => AddItem();
            btnUpdate.Click += (s, e) => UpdateItem();
            btnDelete.Click += (s, e) => DeleteItem();
            btnClear.Click += (s, e) => ClearFormWithPrompt();

            // The control added last is laid out first (title on the left, buttons on the right, status fills).
            formHeader.Controls.Add(lblStatus);
            formHeader.Controls.Add(buttons);
            formHeader.Controls.Add(lblMode);
            formHeader.Controls.Add(lblFormTitle);

            // Inputs
            tbItemCode = NewInput();
            tbAssembly = NewInput();
            tbAssembly.AutoCompleteMode = AutoCompleteMode.SuggestAppend;      // suggests names already in use
            tbAssembly.AutoCompleteSource = AutoCompleteSource.CustomSource;
            tbPartNo = NewInput();
            tbItemName = NewInput();
            tbQty = NewNumberInput();
            cbMaterial = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = fontInput,
                ForeColor = TextDark,
                FlatStyle = FlatStyle.Standard,
                Dock = DockStyle.Fill
            };
            cbMaterial.SelectedIndexChanged += OnFormInputChanged;
            btnAddMaterial = NewButton("+", false);
            btnAddMaterial.Dock = DockStyle.Right;
            btnAddMaterial.Width = 28;
            btnAddMaterial.Margin = new Padding(0);
            btnAddMaterial.TabStop = false;
            btnAddMaterial.Click += (s, e) => AddMaterialType();
            tips.SetToolTip(btnAddMaterial, "Add a new material type");
            var materialHost = new Panel { Height = 27, Dock = DockStyle.Top, BackColor = Color.White };
            materialHost.Controls.Add(cbMaterial);
            materialHost.Controls.Add(btnAddMaterial);

            tbSpec = NewInput();
            tbRatePerKg = NewNumberInput();
            tbWeight = NewNumberInput();
            tbProfit = NewNumberInput();
            tbRawRate = NewCalculatedInput(false);
            tbTotalProcess = NewCalculatedInput(false);
            tbActualCost = NewCalculatedInput(false);
            tbSelling = NewCalculatedInput(true);

            // Groups, two per row
            tlpGroups = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 4,
                BackColor = Color.White
            };
            tlpGroups.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 55F));
            tlpGroups.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 45F));
            tlpGroups.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            tlpGroups.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tlpGroups.RowStyles.Add(new RowStyle(SizeType.Absolute, 26F));
            tlpGroups.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            flowItem = NewGroupFlow(true);
            flowRaw = NewGroupFlow(false);
            flowProcess = NewGroupFlow(true);
            flowPrice = NewGroupFlow(false);

            tlpGroups.Controls.Add(NewGroupTitle("Item"), 0, 0);
            tlpGroups.Controls.Add(NewGroupTitle("Raw material"), 1, 0);
            tlpGroups.Controls.Add(flowItem, 0, 1);
            tlpGroups.Controls.Add(flowRaw, 1, 1);
            tlpGroups.Controls.Add(NewGroupTitle("Process cost"), 0, 2);
            tlpGroups.Controls.Add(NewGroupTitle("Cost and price"), 1, 2);
            tlpGroups.Controls.Add(flowProcess, 0, 3);
            tlpGroups.Controls.Add(flowPrice, 1, 3);

            flowItem.Controls.Add(MakeField("Assembly Name *", tbAssembly, 130));
            flowItem.Controls.Add(MakeField("Item Code", tbItemCode, 90));
            flowItem.Controls.Add(MakeField("Part No. *", tbPartNo, 90));
            flowItem.Controls.Add(MakeField("Item Name *", tbItemName, 150));
            flowItem.Controls.Add(MakeField("Qty *", tbQty, 50));

            flowRaw.Controls.Add(MakeField("Material", materialHost, 120));
            flowRaw.Controls.Add(MakeField("Specification", tbSpec, 90));
            flowRaw.Controls.Add(MakeField("Rate / kg", tbRatePerKg, 65));
            flowRaw.Controls.Add(MakeField("Weight (kg)", tbWeight, 65));
            flowRaw.Controls.Add(MakeField("Rate (auto)", tbRawRate, 75));

            flowPrice.Controls.Add(MakeField("Total process (auto)", tbTotalProcess, 115));
            flowPrice.Controls.Add(MakeField("Actual cost (auto)", tbActualCost, 100));
            flowPrice.Controls.Add(MakeField("Profit %", tbProfit, 65));
            flowPrice.Controls.Add(MakeField("Selling price (auto)", tbSelling, 110));

            // Typing in any input refreshes the calculated values and clears the last status message.
            foreach (var t in new[] { tbItemCode, tbAssembly, tbPartNo, tbItemName, tbQty, tbSpec, tbRatePerKg, tbWeight, tbProfit })
            {
                t.TextChanged += OnFormInputChanged;
            }

            tlpGroups.SizeChanged += (s, e) => AdjustFormHeight();

            // The control added last is laid out first (header on top, groups below).
            card.Controls.Add(tlpGroups);
            card.Controls.Add(formHeader);
            card.Resize += (s, e) => AdjustFormHeight();
            card.Height = 260;
            return card;
        }

        private FlowLayoutPanel NewGroupFlow(bool leftColumn)
        {
            return new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                WrapContents = true,
                FlowDirection = FlowDirection.LeftToRight,
                Margin = new Padding(0, 0, leftColumn ? 18 : 0, 0),
                Padding = new Padding(0),
                BackColor = Color.White
            };
        }

        private Label NewGroupTitle(string title)
        {
            return new Label
            {
                Text = title.ToUpperInvariant(),
                Dock = DockStyle.Fill,
                Font = fontSection,
                ForeColor = CoralDark,
                TextAlign = ContentAlignment.BottomLeft,
                Margin = new Padding(0, 0, 0, 2)
            };
        }

        // The form card is exactly as tall as its content, so the grid gets all the remaining height.
        private void AdjustFormHeight()
        {
            if (formCard == null || tlpGroups == null)
            {
                return;
            }
            int wanted = formHeader.Height + tlpGroups.Height + formCard.Padding.Vertical + 4;
            if (formCard.Height != wanted)
            {
                formCard.Height = wanted;
            }
        }

        // The small "+ Add type" button that sits after the last process cost input.
        private Control MakeAddProcessTypeButton()
        {
            var panel = new Panel { Size = new Size(90, 54), Margin = new Padding(0, 0, 10, 2), BackColor = Color.White };
            var btn = NewButton("+ Add type", false);
            btn.Font = fontSection;
            btn.Dock = DockStyle.Bottom;
            btn.Height = 27;
            btn.Click += (s, e) => AddProcessTypeFromDialog();
            tips.SetToolTip(btn, "Add a new process type (for example Grinding or Welding)");
            panel.Controls.Add(btn);
            return panel;
        }

        // ==================================================================
        // Material and process types
        // ==================================================================

        // Reads the material and process types from the database and refreshes the combo box,
        // the process inputs and the grid columns when something changed.
        private void LoadLookups()
        {
            var newMaterials = repo.GetMaterials();
            if (!SameLookups(materials, newMaterials))
            {
                materials = newMaterials;
                FillMaterialCombo(cbMaterial.Text);
            }

            var newTypes = repo.GetProcessTypes();
            if (!SameLookups(processTypes, newTypes))
            {
                RebuildProcessFields(newTypes);
                BuildGridColumns();
            }
        }

        private static bool SameLookups(List<LookupItem> a, List<LookupItem> b)
        {
            if (a.Count != b.Count)
            {
                return false;
            }
            for (int i = 0; i < a.Count; i++)
            {
                if (a[i].Id != b[i].Id || a[i].Name != b[i].Name)
                {
                    return false;
                }
            }
            return true;
        }

        private void FillMaterialCombo(string keep)
        {
            bool wasDirty = IsDirty();
            cbMaterial.BeginUpdate();
            cbMaterial.Items.Clear();
            cbMaterial.Items.Add("");
            foreach (var m in materials)
            {
                cbMaterial.Items.Add(m.Name);
            }
            cbMaterial.EndUpdate();
            SetMaterial(keep);
            if (!wasDirty)
            {
                savedSnapshot = Snapshot();
            }
        }

        // Selects the material in the combo box. A name that is not in the list (should not happen) is added so it is not lost.
        private void SetMaterial(string name)
        {
            name = (name ?? "").Trim();
            if (name.Length == 0)
            {
                cbMaterial.SelectedIndex = 0;
                return;
            }
            for (int i = 0; i < cbMaterial.Items.Count; i++)
            {
                if (string.Equals((string)cbMaterial.Items[i], name, StringComparison.OrdinalIgnoreCase))
                {
                    cbMaterial.SelectedIndex = i;
                    return;
                }
            }
            cbMaterial.SelectedIndex = cbMaterial.Items.Add(name);
        }

        private string SelectedMaterial()
        {
            return cbMaterial.SelectedItem == null ? "" : ((string)cbMaterial.SelectedItem).Trim();
        }

        // Rebuilds one cost input per process type. Values already typed are kept.
        private void RebuildProcessFields(List<LookupItem> types)
        {
            bool wasDirty = IsDirty();
            var typed = new Dictionary<long, string>();
            foreach (var pair in processBoxes)
            {
                typed[pair.Key] = pair.Value.Text;
            }

            flowProcess.SuspendLayout();
            foreach (var c in flowProcess.Controls.Cast<Control>().ToList())
            {
                flowProcess.Controls.Remove(c);
                c.Dispose();
            }
            processBoxes.Clear();
            processTypes = types;

            foreach (var type in types)
            {
                var box = NewNumberInput();
                string text;
                if (typed.TryGetValue(type.Id, out text))
                {
                    box.Text = text;
                }
                box.TextChanged += OnFormInputChanged;
                processBoxes[type.Id] = box;
                flowProcess.Controls.Add(MakeField(type.Name, box, 72));
            }
            flowProcess.Controls.Add(MakeAddProcessTypeButton());
            flowProcess.ResumeLayout(true);

            UpdateCalculated();
            if (!wasDirty)
            {
                savedSnapshot = Snapshot();
            }
        }

        private void AddMaterialType()
        {
            if (!dbReady)
            {
                return;
            }
            var name = TextPrompt.Ask(this, "Add material type", "Name of the new material (for example Brass or SS 304):",
                v => ValidateTypeName(v, repo.MaterialExists));
            if (name == null)
            {
                return;
            }
            try
            {
                repo.AddMaterial(name);
                materials = repo.GetMaterials();
                FillMaterialCombo(name);
                SetStatus("Material \"" + name + "\" added.");
                cbMaterial.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not add the material:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void AddProcessTypeFromDialog()
        {
            if (!dbReady)
            {
                return;
            }
            var name = TextPrompt.Ask(this, "Add process type", "Name of the new process (for example Grinding or Welding):",
                v => ValidateTypeName(v, repo.ProcessTypeExists));
            if (name == null)
            {
                return;
            }
            try
            {
                var id = repo.AddProcessType(name);
                RebuildProcessFields(repo.GetProcessTypes());
                BuildGridColumns();
                Reload(currentId);
                SetStatus("Process \"" + name + "\" added.");

                TextBox box;
                if (processBoxes.TryGetValue(id, out box))
                {
                    box.Focus();
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not add the process type:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // Returns the problem with the name, or null when it can be used.
        internal static string ValidateTypeName(string value, Func<string, bool> exists)
        {
            var name = (value ?? "").Trim();
            if (name.Length == 0)
            {
                return "Please enter a name.";
            }
            if (name.Length > 30)
            {
                return "Please use 30 characters or fewer.";
            }
            try
            {
                if (exists(name))
                {
                    return "\"" + name + "\" already exists.";
                }
            }
            catch (Exception ex)
            {
                return "Database error: " + ex.Message;
            }
            return null;
        }

        // A small modal box that asks for one name and checks it before closing.
        internal class TextPrompt : Form
        {
            private readonly TextBox tb = new TextBox();
            private readonly Label lblError = new Label();
            private readonly Func<string, string> validate;

            private string Value { get; set; }

            private TextPrompt(string title, string prompt, Func<string, string> validate)
            {
                this.validate = validate;
                Text = title;
                Font = new Font("Segoe UI", 9F);
                FormBorderStyle = FormBorderStyle.FixedDialog;
                MaximizeBox = false;
                MinimizeBox = false;
                ShowInTaskbar = false;
                StartPosition = FormStartPosition.CenterParent;
                ClientSize = new Size(380, 156);
                BackColor = Color.White;

                var lbl = new Label { Text = prompt, Left = 16, Top = 16, Width = 348, Height = 20 };
                tb.SetBounds(16, 42, 348, 26);
                tb.MaxLength = 30;
                lblError.SetBounds(16, 74, 348, 20);
                lblError.ForeColor = CoralDark;

                var ok = new Button { Text = "Add", Left = 198, Top = 108, Width = 80, Height = 30 };
                var cancel = new Button { Text = "Cancel", Left = 284, Top = 108, Width = 80, Height = 30, DialogResult = DialogResult.Cancel };
                ok.Click += (s, e) =>
                {
                    var error = this.validate(tb.Text);
                    if (error != null)
                    {
                        lblError.Text = error;
                        tb.Focus();
                        tb.SelectAll();
                        return;
                    }
                    Value = tb.Text.Trim();
                    DialogResult = DialogResult.OK;
                };
                tb.TextChanged += (s, e) => lblError.Text = "";

                Controls.AddRange(new Control[] { lbl, tb, lblError, ok, cancel });
                AcceptButton = ok;
                CancelButton = cancel;
            }

            // Returns the accepted name, or null when the box was cancelled.
            public static string Ask(IWin32Window owner, string title, string prompt, Func<string, string> validate)
            {
                using (var dialog = new TextPrompt(title, prompt, validate))
                {
                    return dialog.ShowDialog(owner) == DialogResult.OK ? dialog.Value : null;
                }
            }
        }

        // DataGridView with double buffering switched on, so scrolling and repainting the header does not flicker.
        private class BufferedGrid : DataGridView
        {
            public BufferedGrid()
            {
                DoubleBuffered = true;
            }
        }

        // ==================================================================
        // Form <-> item
        // ==================================================================

        private void OnFormInputChanged(object sender, EventArgs e)
        {
            UpdateCalculated();
            lblStatus.Text = "";
        }

        // Lenient read used for the live preview: anything that is not a number counts as 0.
        private static double Num(TextBox box)
        {
            double value;
            return double.TryParse(box.Text.Trim(), NumberStyles.Number, CultureInfo.CurrentCulture, out value) ? value : 0;
        }

        private static string Money(double value)
        {
            return value.ToString("N2", Indian);
        }

        private static string Plain(double value)
        {
            return value == 0 ? "" : value.ToString("0.####", CultureInfo.CurrentCulture);
        }

        private void UpdateCalculated()
        {
            var preview = new SpareItem
            {
                RatePerKg = Num(tbRatePerKg),
                Weight = Num(tbWeight),
                ProfitPercent = Num(tbProfit)
            };
            foreach (var pair in processBoxes)
            {
                preview.ProcessCosts[pair.Key] = Num(pair.Value);
            }
            preview.Recalculate();
            tbRawRate.Text = Money(preview.RawRate);
            tbTotalProcess.Text = Money(preview.TotalProcess);
            tbActualCost.Text = Money(preview.ActualCost);
            tbSelling.Text = Money(preview.SellingPrice);
        }

        private string Snapshot()
        {
            var parts = new List<string>
            {
                tbItemCode.Text, tbAssembly.Text, tbPartNo.Text, tbItemName.Text, tbQty.Text, SelectedMaterial(), tbSpec.Text,
                tbRatePerKg.Text, tbWeight.Text, tbProfit.Text
            };
            foreach (var type in processTypes)
            {
                TextBox box;
                parts.Add(processBoxes.TryGetValue(type.Id, out box) ? box.Text : "");
            }
            return string.Join("|", parts);
        }

        private bool IsDirty()
        {
            return Snapshot() != savedSnapshot;
        }

        private void LoadIntoForm(SpareItem item)
        {
            currentId = item.Id;
            tbItemCode.Text = item.ItemCode;
            tbAssembly.Text = item.AssemblyName;
            tbPartNo.Text = item.PartNo;
            tbItemName.Text = item.ItemName;
            tbQty.Text = item.Qty.ToString(CultureInfo.CurrentCulture);
            SetMaterial(item.Material);
            tbSpec.Text = item.Specification;
            tbRatePerKg.Text = Plain(item.RatePerKg);
            tbWeight.Text = Plain(item.Weight);
            tbProfit.Text = Plain(item.ProfitPercent);
            foreach (var pair in processBoxes)
            {
                pair.Value.Text = Plain(item.GetProcessCost(pair.Key));
            }
            UpdateCalculated();

            SetEditMode(true);
            lblMode.Text = "Editing item: " + ItemLabel(item.ItemCode, item.PartNo);
            lblStatus.Text = "";
            savedSnapshot = Snapshot();
        }

        // Empties the form and switches back to entering a new item.
        private void ClearForm()
        {
            currentId = 0;
            tbItemCode.Clear();
            tbAssembly.Clear();
            tbPartNo.Clear();
            tbItemName.Clear();
            tbQty.Text = "1";
            if (cbMaterial.Items.Count > 0)
            {
                cbMaterial.SelectedIndex = 0;
            }
            tbSpec.Clear();
            tbRatePerKg.Clear();
            tbWeight.Clear();
            tbProfit.Clear();
            foreach (var box in processBoxes.Values)
            {
                box.Clear();
            }
            UpdateCalculated();

            SetEditMode(false);
            lblMode.Text = "New item";
            lblStatus.Text = "";
            savedSnapshot = Snapshot();

            loading = true;
            try
            {
                dgv.ClearSelection();
                dgv.CurrentCell = null;
            }
            finally
            {
                loading = false;
            }
        }

        private void ClearFormWithPrompt()
        {
            if (IsDirty() && !Confirm("The form has changes that have not been saved.\n\nClear it anyway?", "Unsaved changes"))
            {
                return;
            }
            ClearForm();
            tbItemCode.Focus();
        }

        private void SetEditMode(bool editing)
        {
            btnAdd.Enabled = !editing;
            btnUpdate.Enabled = editing;
            btnDelete.Enabled = editing;
        }

        // ==================================================================
        // Validation
        // ==================================================================

        private void Warn(string message, Control focusTarget)
        {
            MessageBox.Show(message, "Validation", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            if (focusTarget != null)
            {
                focusTarget.Focus();
            }
        }

        private bool Confirm(string message, string title)
        {
            return MessageBox.Show(message, title, MessageBoxButtons.YesNo, MessageBoxIcon.Question,
                MessageBoxDefaultButton.Button2) == DialogResult.Yes;
        }

        // Empty means 0. Anything else must be a number that is not negative.
        private bool TryNumber(TextBox box, string name, out double value)
        {
            value = 0;
            var text = box.Text.Trim();
            if (text.Length == 0)
            {
                return true;
            }
            if (!double.TryParse(text, NumberStyles.Number, CultureInfo.CurrentCulture, out value) || value < 0)
            {
                Warn(name + " must be a number that is not negative.", box);
                return false;
            }
            return true;
        }

        // Checks every input and builds the item. Returns false (after telling the user) if anything is wrong.
        private bool TryReadForm(out SpareItem item)
        {
            item = null;

            var code = tbItemCode.Text.Trim();          // optional
            var assembly = tbAssembly.Text.Trim();
            var part = tbPartNo.Text.Trim();
            var name = tbItemName.Text.Trim();
            if (assembly.Length == 0)
            {
                Warn("Please enter the Assembly Name.", tbAssembly);
                return false;
            }
            if (part.Length == 0)
            {
                Warn("Please enter the Part No.", tbPartNo);
                return false;
            }
            if (name.Length == 0)
            {
                Warn("Please enter the Item Name.", tbItemName);
                return false;
            }

            int qty;
            if (tbQty.Text.Trim().Length == 0)
            {
                Warn("Please enter the Qty.", tbQty);
                return false;
            }
            if (!int.TryParse(tbQty.Text.Trim(), NumberStyles.Integer, CultureInfo.CurrentCulture, out qty) || qty <= 0)
            {
                Warn("Qty must be a whole number greater than zero.", tbQty);
                return false;
            }

            double ratePerKg, weight, profit;
            if (!TryNumber(tbRatePerKg, "Rate per kg", out ratePerKg) ||
                !TryNumber(tbWeight, "Weight", out weight) ||
                !TryNumber(tbProfit, "Profit %", out profit))
            {
                return false;
            }

            var costs = new Dictionary<long, double>();
            foreach (var type in processTypes)
            {
                double cost;
                if (!TryNumber(processBoxes[type.Id], type.Name + " cost", out cost))
                {
                    return false;
                }
                if (cost > 0)
                {
                    costs[type.Id] = cost;
                }
            }

            item = new SpareItem
            {
                Id = currentId,
                CategoryId = categoryId,
                ItemCode = code,
                AssemblyName = assembly,
                PartNo = part,
                ItemName = name,
                Qty = qty,
                Material = SelectedMaterial(),
                Specification = tbSpec.Text.Trim(),
                RatePerKg = ratePerKg,
                Weight = weight,
                ProcessCosts = costs,
                ProfitPercent = profit
            };
            item.Recalculate();
            return true;
        }

        // ==================================================================
        // Create / update / delete
        // ==================================================================

        private void AddItem()
        {
            if (categoryId <= 0)
            {
                MessageBox.Show("Choose a category in the Spare List menu first.", "Category", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            SpareItem item;
            if (!TryReadForm(out item))
            {
                return;
            }

            try
            {
                if (item.ItemCode.Length > 0 && repo.ItemCodeExists(item.ItemCode, 0))
                {
                    Warn("Item Code \"" + item.ItemCode + "\" already exists. Item codes must be unique.\n\n" +
                         "Select it in the grid to edit it, or enter a different code.", tbItemCode);
                    return;
                }

                item.Id = repo.Insert(item);
                Reload(item.Id);
                LoadIntoForm(item);
                SetStatus("Item added.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not save the item:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void UpdateItem()
        {
            if (currentId == 0)
            {
                return;
            }
            SpareItem item;
            if (!TryReadForm(out item))
            {
                return;
            }

            try
            {
                if (item.ItemCode.Length > 0 && repo.ItemCodeExists(item.ItemCode, item.Id))
                {
                    Warn("Item Code \"" + item.ItemCode + "\" is already used by another item.", tbItemCode);
                    return;
                }
                if (!Confirm("Update the saved details of item \"" + ItemLabel(item.ItemCode, item.PartNo) + "\"?", "Confirm update"))
                {
                    return;
                }

                repo.Update(item);
                Reload(item.Id);
                LoadIntoForm(item);
                SetStatus("Item updated.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not update the item:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteItem()
        {
            if (currentId == 0)
            {
                return;
            }
            var code = ItemLabel(tbItemCode.Text.Trim(), tbPartNo.Text.Trim());
            if (!Confirm("Delete item \"" + code + "\" permanently?\n\nThis cannot be undone.", "Confirm delete"))
            {
                return;
            }

            try
            {
                repo.Delete(currentId);
                ClearForm();
                Reload(0);
                SetStatus("Item deleted.");
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not delete the item:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        // What to call an item in messages: its Item Code, or its Part No. when it has no code.
        private static string ItemLabel(string itemCode, string partNo)
        {
            return string.IsNullOrWhiteSpace(itemCode) ? partNo : itemCode;
        }

        private void SetStatus(string text)
        {
            lblStatus.ForeColor = Success;
            lblStatus.Text = text;
        }

        // ==================================================================
        // Grid
        // ==================================================================

        // Reads the (filtered) items from the database into the grid and re-selects the given item.
        private void Reload(long selectId)
        {
            if (!dbReady)
            {
                return;
            }

            if (categoryId <= 0)
            {
                shownItems = new List<SpareItem>();
                loading = true;
                try
                {
                    FillGrid(shownItems);
                }
                finally
                {
                    loading = false;
                }
                lblGridTitle.Text = "Choose a category in the Spare List menu, or add a new one";
                return;
            }

            loading = true;
            try
            {
                RefreshAssemblyNames();

                var code = tbFilterCode.Text.Trim();
                var assembly = cbFilterAssembly.SelectedIndex > 0 ? (string)cbFilterAssembly.SelectedItem : "";
                var part = tbFilterPart.Text.Trim();
                var name = tbFilterName.Text.Trim();

                List<SpareItem> items = repo.GetAll(categoryId, code, assembly, part, name);
                int total = repo.Count(categoryId);
                shownItems = items;
                FillGrid(items);

                var title = categoryName.Length > 0 ? categoryName : "Spare List";
                bool filtered = code.Length > 0 || assembly.Length > 0 || part.Length > 0 || name.Length > 0;
                lblGridTitle.Text = filtered
                    ? title + "  -  " + items.Count + " of " + total + " items match"
                    : title + "  -  " + total + (total == 1 ? " item" : " items");

                SelectRow(selectId);
                errorShown = false;
            }
            catch (Exception ex)
            {
                shownItems = new List<SpareItem>();
                dgv.Rows.Clear();
                lblGridTitle.Text = "Database not available";
                ShowDatabaseError(ex);
            }
            finally
            {
                loading = false;
            }
        }

        // Fills the Assembly Name drop-down of the filter (and the suggestions of the entry box) from the data of this category.
        private void RefreshAssemblyNames()
        {
            var names = repo.GetAssemblyNames(categoryId);

            var source = new AutoCompleteStringCollection();
            source.AddRange(names.ToArray());
            tbAssembly.AutoCompleteCustomSource = source;

            bool same = cbFilterAssembly.Items.Count == names.Count + 1;
            for (int i = 0; same && i < names.Count; i++)
            {
                same = names[i] == (string)cbFilterAssembly.Items[i + 1];
            }
            if (same)
            {
                return;
            }

            var selected = cbFilterAssembly.SelectedIndex > 0 ? (string)cbFilterAssembly.SelectedItem : "";
            suppressFilter = true;
            try
            {
                cbFilterAssembly.BeginUpdate();
                cbFilterAssembly.Items.Clear();
                cbFilterAssembly.Items.Add(AllAssemblies);
                cbFilterAssembly.Items.AddRange(names.Cast<object>().ToArray());
                int index = names.FindIndex(n => string.Equals(n, selected, StringComparison.OrdinalIgnoreCase));
                cbFilterAssembly.SelectedIndex = index >= 0 ? index + 1 : 0;      // a name that no longer exists falls back to "All"
                cbFilterAssembly.EndUpdate();
            }
            finally
            {
                suppressFilter = false;
            }
        }

        // Shows the spare list of another category. Returns false when the user chose to stay (unsaved changes).
        public bool SetCategory(long id, string name)
        {
            if (id > 0 && id == categoryId)
            {
                return true;        // already showing this category: leave the form and filters as they are
            }
            if (id != categoryId && IsDirty() &&
                !Confirm("The form has changes that have not been saved.\n\nSwitch category and discard them?", "Unsaved changes"))
            {
                return false;
            }

            categoryId = id;
            categoryName = name ?? "";

            suppressFilter = true;
            try
            {
                tbFilterCode.Clear();
                tbFilterPart.Clear();
                tbFilterName.Clear();
                cbFilterAssembly.Items.Clear();
                cbFilterAssembly.Items.Add(AllAssemblies);
                cbFilterAssembly.SelectedIndex = 0;
            }
            finally
            {
                suppressFilter = false;
            }
            filterTimer.Stop();

            ClearForm();
            formCard.Enabled = categoryId > 0;
            btnExport.Enabled = categoryId > 0;
            Reload(0);
            return true;
        }

        // "Pumps" -> "Pumps_", for use at the start of a file name.
        private static string SafeFileName(string text)
        {
            if (string.IsNullOrWhiteSpace(text))
            {
                return "";
            }
            var invalid = Path.GetInvalidFileNameChars();
            var chars = text.Trim().Select(c => invalid.Contains(c) ? '_' : c).ToArray();
            return new string(chars) + "_";
        }

        // Exports the items shown in the grid to an Excel file, one worksheet per assembly name.
        private void ExportToExcel()
        {
            if (shownItems.Count == 0)
            {
                MessageBox.Show("There are no items in the grid to export.", "Export to Excel", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string path;
            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "Export the spare list to Excel";
                dialog.Filter = "Excel workbook (*.xlsx)|*.xlsx";
                dialog.DefaultExt = "xlsx";
                dialog.FileName = "SpareList_" + SafeFileName(categoryName) + DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + ".xlsx";
                dialog.OverwritePrompt = true;
                if (dialog.ShowDialog(this) != DialogResult.OK)
                {
                    return;
                }
                path = dialog.FileName;
            }

            var previousCursor = Cursor;
            Cursor = Cursors.WaitCursor;
            btnExport.Enabled = false;
            try
            {
                int sheets = SpareListExcelExport.Export(shownItems, processTypes, path, categoryName);
                Cursor = previousCursor;
                SetStatus("Exported " + shownItems.Count + (shownItems.Count == 1 ? " item" : " items") +
                          " to " + sheets + (sheets == 1 ? " sheet." : " sheets."));
                if (Confirm("The spare list was exported to:\n" + path + "\n\nOpen the file now?", "Export to Excel"))
                {
                    Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
                }
            }
            catch (COMException ex)
            {
                Cursor = previousCursor;
                MessageBox.Show("Excel could not create the file. Microsoft Excel must be installed, and the file must not be open in Excel.\n\n" + ex.Message,
                    "Export to Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            catch (Exception ex)
            {
                Cursor = previousCursor;
                MessageBox.Show("The export failed:\n" + ex.Message, "Export to Excel", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                Cursor = previousCursor;
                btnExport.Enabled = true;
            }
        }

        // Rows are added by code; each row remembers its SpareItem in Tag.
        private void FillGrid(List<SpareItem> items)
        {
            var selectors = new List<Func<SpareItem, int, object>>();
            foreach (DataGridViewColumn col in dgv.Columns)
            {
                selectors.Add((Func<SpareItem, int, object>)col.Tag);
            }

            var rows = new List<DataGridViewRow>(items.Count);
            int number = 0;
            foreach (var item in items)
            {
                number++;
                var values = new object[selectors.Count];
                for (int c = 0; c < selectors.Count; c++)
                {
                    values[c] = selectors[c](item, number);
                }
                var row = new DataGridViewRow();
                row.CreateCells(dgv, values);
                row.Tag = item;
                rows.Add(row);
            }

            dgv.SuspendLayout();
            dgv.Rows.Clear();
            dgv.Rows.AddRange(rows.ToArray());
            dgv.ResumeLayout();
        }

        private void SelectRow(long id)
        {
            dgv.ClearSelection();
            if (id <= 0)
            {
                dgv.CurrentCell = null;
                return;
            }
            foreach (DataGridViewRow row in dgv.Rows)
            {
                var item = row.Tag as SpareItem;
                if (item != null && item.Id == id)
                {
                    dgv.CurrentCell = row.Cells["colItemCode"];
                    row.Selected = true;
                    return;
                }
            }
            dgv.CurrentCell = null;
        }

        private void Grid_SelectionChanged(object sender, EventArgs e)
        {
            if (loading || dgv.SelectedRows.Count == 0)
            {
                return;
            }
            var selected = dgv.SelectedRows[0].Tag as SpareItem;
            if (selected == null || selected.Id == currentId)
            {
                return;
            }

            if (IsDirty() && !Confirm("The form has changes that have not been saved.\n\nLoad the selected item and discard them?", "Unsaved changes"))
            {
                // Put the highlight back on the item that is still on the form.
                loading = true;
                try
                {
                    SelectRow(currentId);
                }
                finally
                {
                    loading = false;
                }
                return;
            }

            // Show the latest saved values rather than the copy held by the grid.
            try
            {
                var fresh = repo.GetById(selected.Id) ?? selected;
                LoadIntoForm(fresh);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not read the item:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void ShowDatabaseError(Exception ex)
        {
            if (errorShown)
            {
                return;
            }
            errorShown = true;
            MessageBox.Show(
                "The spare list database could not be opened:\n\n" + ex.Message +
                "\n\nDatabase file: " + SpareListRepository.DbPath,
                "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}