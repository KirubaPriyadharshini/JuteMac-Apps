using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Spare List" sub menu in the sidebar: one entry per category and "+ Add new" at the end.
    // Clicking a category shows only that category's spare list.
    public partial class Form1
    {
        private const int SubMenuItemHeight = 36;

        private readonly SpareListRepository spareRepo = new SpareListRepository();
        private FlowLayoutPanel panelSpareSub;
        private List<LookupItem> spareCategories = new List<LookupItem>();
        private long currentSpareCategoryId;
        private readonly ToolTip spareTips = new ToolTip();

        // Builds the (empty, hidden) sub menu and puts it in the sidebar right under the Spare List button.
        private void BuildSpareSubMenu()
        {
            panelSpareSub = new FlowLayoutPanel
            {
                Dock = DockStyle.Top,
                FlowDirection = FlowDirection.TopDown,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = SidebarDeep,
                Margin = new Padding(0),
                Padding = new Padding(0),
                Visible = false
            };
            panelSidebar.Controls.Add(panelSpareSub);
            // The control with the higher index is docked first: this places the sub menu between Spare List and Procurement.
            panelSidebar.Controls.SetChildIndex(panelSpareSub, panelSidebar.Controls.GetChildIndex(btnNavSpareList));
        }

        // Re-reads the categories and redraws the sub menu.
        private void LoadSpareCategories()
        {
            spareRepo.EnsureDatabase();
            spareCategories = spareRepo.GetCategories();

            if (currentSpareCategoryId != 0 && !spareCategories.Exists(c => c.Id == currentSpareCategoryId))
            {
                currentSpareCategoryId = 0;
            }
            if (currentSpareCategoryId == 0 && spareCategories.Count > 0)
            {
                currentSpareCategoryId = spareCategories[0].Id;
            }
            RenderSpareSubMenu();
        }

        private void RenderSpareSubMenu()
        {
            panelSpareSub.SuspendLayout();
            foreach (var c in new List<Control>(panelSpareSub.Controls.Cast<Control>()))
            {
                panelSpareSub.Controls.Remove(c);
                c.Dispose();
            }

            foreach (var category in spareCategories)
            {
                var item = category;
                var button = NewSubMenuButton(item.Name, item.Id == currentSpareCategoryId, false);
                button.Click += (s, e) => SelectSpareCategory(item);
                panelSpareSub.Controls.Add(button);
            }

            var add = NewSubMenuButton("+  Add new", false, true);
            add.Click += (s, e) => AddSpareCategory();
            panelSpareSub.Controls.Add(add);
            panelSpareSub.ResumeLayout(true);
        }

        private Button NewSubMenuButton(string text, bool active, bool isAdd)
        {
            var b = new Button
            {
                Text = text,
                Size = new Size(panelSidebar.ClientSize.Width, SubMenuItemHeight),
                Margin = new Padding(0),
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Flat,
                TextAlign = ContentAlignment.MiddleLeft,
                Padding = new Padding(44, 0, 8, 0),
                Cursor = Cursors.Hand,
                TabStop = false,
                BackColor = active ? NavHover : SidebarDeep,
                ForeColor = isAdd ? Color.FromArgb(255, 160, 140) : (active ? Color.White : NavText),
                Font = (active || isAdd) ? fontSection : fontBase
            };
            b.FlatAppearance.BorderSize = 0;
            b.FlatAppearance.MouseOverBackColor = NavHover;
            b.FlatAppearance.MouseDownBackColor = NavHover;
            if (active)
            {
                // coral marker on the left edge for the open category
                b.Paint += (s, e) =>
                {
                    using (var brush = new SolidBrush(Coral))
                    {
                        e.Graphics.FillRectangle(brush, 0, 0, 5, b.Height);
                    }
                };
            }
            if (!isAdd)
            {
                spareTips.SetToolTip(b, text);
            }
            return b;
        }

        // Shows the sub menu and the spare list of the current category.
        private void ShowSpareListView()
        {
            try
            {
                LoadSpareCategories();
            }
            catch (Exception ex)
            {
                MessageBox.Show("The spare list database could not be opened:\n\n" + ex.Message +
                    "\n\nDatabase file: " + SpareListRepository.DbPath, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            panelQuotationView.Visible = false;
            panelProcurementView.Visible = false;
            HideExtraViews();
            panelSpareSub.Visible = true;
            SetActiveNav(btnNavSpareList);

            var current = spareCategories.Find(c => c.Id == currentSpareCategoryId);
            spareListView.SetCategory(current == null ? 0 : current.Id, current == null ? "" : current.Name);
            spareListView.Visible = true;
            UpdateSpareHeader(current);

            if (current == null)
            {
                // No category yet: ask for the first one right away.
                AddSpareCategory();
            }
        }

        private void UpdateSpareHeader(LookupItem category)
        {
            lblPageTitle.Text = category == null ? "Spare List" : "Spare List  -  " + category.Name;
            lblPageSubtitle.Text = category == null
                ? "Add a category to start a spare list"
                : "Costing sheet for the spare items of this category: material, process cost and selling price";
        }

        private void CollapseSpareMenu()
        {
            if (panelSpareSub != null)
            {
                panelSpareSub.Visible = false;
            }
        }

        private void SelectSpareCategory(LookupItem category)
        {
            if (category.Id == currentSpareCategoryId && spareListView.Visible)
            {
                return;
            }
            if (!spareListView.SetCategory(category.Id, category.Name))
            {
                return;     // the user chose to stay on the unsaved item
            }
            currentSpareCategoryId = category.Id;
            RenderSpareSubMenu();
            UpdateSpareHeader(category);
        }

        // "+ Add new": asks for a name, saves the category and opens its (empty) spare list.
        private void AddSpareCategory()
        {
            var name = SpareListView.TextPrompt.Ask(this, "Add category",
                "Name of the new category (for example Pumps or Motors):",
                v => SpareListView.ValidateTypeName(v, spareRepo.CategoryExists));
            if (name == null)
            {
                return;
            }

            try
            {
                var id = spareRepo.AddCategory(name);
                spareCategories = spareRepo.GetCategories();
                var created = spareCategories.Find(c => c.Id == id);
                if (created != null)
                {
                    SelectSpareCategory(created);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Could not add the category:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}