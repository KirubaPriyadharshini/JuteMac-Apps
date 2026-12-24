using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Search spare list" window of the quotation page: filter by category, assembly name and item name,
    // and see the items with their selling price, grouped by assembly name.
    public class SpareSearchForm : Form
    {
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color BlueTint = ColorTranslator.FromHtml("#E4F0F7");
        private static readonly Color AppBack = ColorTranslator.FromHtml("#F2F5F8");
        private static readonly Color CardBorder = ColorTranslator.FromHtml("#DDE5EC");
        private static readonly Color RowLine = ColorTranslator.FromHtml("#EAF0F4");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");

        private const string AllCategories = "All categories";
        private const string AllAssemblies = "All assemblies";
        private const string GroupRow = "group";
        private const string ItemRow = "item";

        private readonly SpareListRepository repo = new SpareListRepository();
        private readonly Font fontBase = new Font("Segoe UI", 9F);
        private readonly Font fontInput = new Font("Segoe UI", 10F);
        private readonly Font fontLabel = new Font("Segoe UI Semibold", 8.5F);
        private readonly Font fontGroup = new Font("Segoe UI Semibold", 9.5F);

        private ComboBox cboCategory, cboAssembly;
        private TextBox txtItem;
        private DataGridView grid;
        private Label lblCount;
        private bool loading;

        public SpareSearchForm()
        {
            Text = "Search spare list";
            Font = fontBase;
            BackColor = AppBack;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(760, 580);
            MinimumSize = new Size(560, 400);
            ShowInTaskbar = false;
            KeyPreview = true;

            BuildLayout();

            Load += (s, e) => LoadFilters();
            KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Escape)
                {
                    Close();
                }
            };
        }

        // ==================================================================
        // Layout
        // ==================================================================

        private void BuildLayout()
        {
            var outer = new Panel { Dock = DockStyle.Fill, Padding = new Padding(16), BackColor = AppBack };

            // ---- filters ----
            var filters = NewCard();
            filters.Dock = DockStyle.Top;
            filters.Height = 92;
            filters.Padding = new Padding(14, 10, 14, 10);

            var table = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 4, RowCount = 2, BackColor = Color.White };
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 32F));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 32F));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 36F));
            table.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80F));
            table.RowStyles.Add(new RowStyle(SizeType.Absolute, 22F));
            table.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            table.Controls.Add(NewLabel("CATEGORY"), 0, 0);
            table.Controls.Add(NewLabel("ASSEMBLY NAME"), 1, 0);
            table.Controls.Add(NewLabel("ITEM NAME"), 2, 0);

            cboCategory = NewCombo();
            cboCategory.SelectedIndexChanged += (s, e) => CategoryChanged();
            table.Controls.Add(cboCategory, 0, 1);

            cboAssembly = NewCombo();
            cboAssembly.SelectedIndexChanged += (s, e) => Search();
            table.Controls.Add(cboAssembly, 1, 1);

            txtItem = new TextBox
            {
                Dock = DockStyle.Top,
                Font = fontInput,
                BorderStyle = BorderStyle.FixedSingle,
                Margin = new Padding(0, 2, 10, 0)
            };
            txtItem.TextChanged += (s, e) => Search();
            table.Controls.Add(txtItem, 2, 1);

            var clear = new Button
            {
                Text = "Clear",
                Dock = DockStyle.Top,
                Height = 30,
                Margin = new Padding(0, 1, 0, 0),
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = BlueColor,
                Font = new Font("Segoe UI Semibold", 9.5F),
                Cursor = Cursors.Hand
            };
            clear.FlatAppearance.BorderColor = BlueColor;
            clear.FlatAppearance.MouseOverBackColor = BlueTint;
            clear.FlatAppearance.MouseDownBackColor = BlueTint;
            clear.Click += (s, e) => ClearFilters();
            table.Controls.Add(clear, 3, 1);
            filters.Controls.Add(table);

            // ---- results ----
            var results = NewCard();
            results.Dock = DockStyle.Fill;
            results.Padding = new Padding(12, 8, 12, 12);

            lblCount = new Label
            {
                Dock = DockStyle.Top,
                Height = 26,
                Font = fontLabel,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.MiddleLeft
            };

            grid = new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = true,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = false,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BorderStyle = BorderStyle.None,
                BackgroundColor = Color.White,
                EnableHeadersVisualStyles = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells,
                ColumnHeadersBorderStyle = DataGridViewHeaderBorderStyle.None,
                ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize,
                CellBorderStyle = DataGridViewCellBorderStyle.SingleHorizontal,
                GridColor = RowLine
            };
            var header = grid.ColumnHeadersDefaultCellStyle;
            header.BackColor = BlueColor;
            header.ForeColor = Color.White;
            header.SelectionBackColor = BlueColor;
            header.SelectionForeColor = Color.White;
            header.Font = new Font("Segoe UI Semibold", 9F);
            header.WrapMode = DataGridViewTriState.True;
            header.Padding = new Padding(4, 6, 4, 6);
            grid.DefaultCellStyle.ForeColor = TextDark;
            grid.DefaultCellStyle.SelectionBackColor = BlueTint;
            grid.DefaultCellStyle.SelectionForeColor = TextDark;
            grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.DefaultCellStyle.Padding = new Padding(4, 4, 4, 4);
            grid.DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopLeft;

            var name = new DataGridViewTextBoxColumn { Name = "colName", HeaderText = "Item name", FillWeight = 70, SortMode = DataGridViewColumnSortMode.NotSortable };
            var price = new DataGridViewTextBoxColumn { Name = "colPrice", HeaderText = "Selling price (Rs.)", FillWeight = 30, SortMode = DataGridViewColumnSortMode.NotSortable };
            price.DefaultCellStyle.Alignment = DataGridViewContentAlignment.TopRight;
            price.HeaderCell.Style.Alignment = DataGridViewContentAlignment.MiddleRight;
            grid.Columns.Add(name);
            grid.Columns.Add(price);
            grid.SelectionChanged += (s, e) => KeepGroupRowsUnselected();

            results.Controls.Add(grid);
            results.Controls.Add(lblCount);

            outer.Controls.Add(results);
            outer.Controls.Add(new Panel { Dock = DockStyle.Top, Height = 12, BackColor = AppBack });
            outer.Controls.Add(filters);
            Controls.Add(outer);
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
                Dock = DockStyle.Fill,
                Font = fontLabel,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.BottomLeft
            };
        }

        private ComboBox NewCombo()
        {
            return new ComboBox
            {
                Dock = DockStyle.Top,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = fontInput,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                Margin = new Padding(0, 2, 10, 0),
                DropDownWidth = 260
            };
        }

        // ==================================================================
        // Filters and search
        // ==================================================================

        private void LoadFilters()
        {
            try
            {
                repo.EnsureDatabase();
                loading = true;
                var categories = new List<LookupItem> { new LookupItem { Id = 0, Name = AllCategories } };
                categories.AddRange(repo.GetCategories());
                cboCategory.DisplayMember = "Name";
                cboCategory.ValueMember = "Id";
                cboCategory.DataSource = categories;
                cboCategory.SelectedIndex = 0;
                FillAssemblies();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The spare list could not be opened:\n\n" + ex.Message + "\n\nDatabase file: " + SpareListRepository.DbPath,
                    "Search spare list", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            finally
            {
                loading = false;
            }
            Search();
            txtItem.Focus();
        }

        private long SelectedCategoryId()
        {
            var item = cboCategory.SelectedItem as LookupItem;
            return item == null ? 0 : item.Id;
        }

        // the assemblies of the chosen category (all of them for "All categories")
        private void FillAssemblies()
        {
            var keep = cboAssembly.SelectedIndex > 0 ? cboAssembly.SelectedItem as string : null;
            var names = new List<string> { AllAssemblies };
            names.AddRange(repo.GetAssemblyNamesOfAny(SelectedCategoryId()));
            cboAssembly.DataSource = names;
            int index = keep == null ? 0 : names.FindIndex(n => string.Equals(n, keep, StringComparison.OrdinalIgnoreCase));
            cboAssembly.SelectedIndex = index < 0 ? 0 : index;
        }

        private void CategoryChanged()
        {
            if (loading)
            {
                return;
            }
            try
            {
                loading = true;
                FillAssemblies();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "Search spare list", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                loading = false;
            }
            Search();
        }

        private void ClearFilters()
        {
            loading = true;
            try
            {
                cboCategory.SelectedIndex = 0;
                FillAssemblies();
                txtItem.Text = "";
            }
            finally
            {
                loading = false;
            }
            Search();
            txtItem.Focus();
        }

        private void Search()
        {
            if (loading || cboCategory.DataSource == null)
            {
                return;
            }

            string assembly = cboAssembly.SelectedIndex > 0 ? cboAssembly.SelectedItem as string : "";
            List<SpareSearchRow> rows;
            try
            {
                rows = repo.SearchPrices(SelectedCategoryId(), assembly, txtItem.Text);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "The search failed:\n\n" + ex.Message, "Search spare list", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }
            ShowRows(rows);
        }

        // ==================================================================
        // Results, grouped by assembly name
        // ==================================================================

        private void ShowRows(List<SpareSearchRow> rows)
        {
            bool allCategories = SelectedCategoryId() == 0;
            grid.SuspendLayout();
            grid.Rows.Clear();

            // one group for every assembly (and category, when the categories are mixed); the rows are already in that order
            var groups = rows.GroupBy(r => new { Assembly = r.AssemblyName ?? "", Category = r.CategoryName ?? "" });
            foreach (var group in groups)
            {
                string title = group.Key.Assembly.Length == 0 ? "(No assembly name)" : group.Key.Assembly;
                if (allCategories)
                {
                    title += "   -   " + group.Key.Category;
                }
                int count = group.Count();
                int headerIndex = grid.Rows.Add(title, count + (count == 1 ? " item" : " items"));
                var header = grid.Rows[headerIndex];
                header.Tag = GroupRow;
                header.DefaultCellStyle.BackColor = BlueTint;
                header.DefaultCellStyle.SelectionBackColor = BlueTint;
                header.DefaultCellStyle.ForeColor = BlueColor;
                header.DefaultCellStyle.SelectionForeColor = BlueColor;
                header.DefaultCellStyle.Font = fontGroup;

                foreach (var row in group)
                {
                    int index = grid.Rows.Add(row.ItemName, row.SellingPrice.ToString("N2", CultureInfo.CurrentCulture));
                    grid.Rows[index].Tag = ItemRow;
                    grid.Rows[index].Cells[0].Style.Padding = new Padding(18, 4, 4, 4);       // indented under the group
                }
            }
            grid.ResumeLayout();
            grid.ClearSelection();

            lblCount.Text = rows.Count == 0
                ? "No items match these filters."
                : rows.Count + (rows.Count == 1 ? " item" : " items") + " in " + groups.Count() + (groups.Count() == 1 ? " group" : " groups");
        }

        // the grey group lines are headings, not items: they cannot be selected
        private void KeepGroupRowsUnselected()
        {
            foreach (DataGridViewRow row in grid.SelectedRows.Cast<DataGridViewRow>().ToList())
            {
                if ((row.Tag as string) == GroupRow)
                {
                    row.Selected = false;
                }
            }
        }
    }
}
