using System;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Search spare list" button of the quotation page.
    public partial class Form1
    {
        private Button btSearchSpare;

        // Placed in the "Add item" row, between Rate and the Add item button.
        private void BuildSpareSearchButton()
        {
            btSearchSpare = new Button
            {
                Text = "Search spare list",
                Dock = DockStyle.Fill,
                Margin = new Padding(0, 1, 10, 1),
                Name = "btSearchSpare"
            };
            StyleSecondaryButton(btSearchSpare);
            btSearchSpare.Click += btSearchSpare_Click;
            tlpDetails.Controls.Add(btSearchSpare, 2, 8);
        }

        private void btSearchSpare_Click(object sender, EventArgs e)
        {
            using (var form = new SpareSearchForm())
            {
                form.ShowDialog(this);
            }
        }
    }
}
