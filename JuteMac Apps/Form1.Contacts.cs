using System;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Contacts" page (clients, vendors and suppliers, see ContactsView.cs) and its sidebar button.
    public partial class Form1
    {
        private ContactsView contactsView;
        private Button btnNavContacts;

        // Creates the sidebar button and the page. The order of the buttons is set in ArrangeSidebar. Called from the constructor.
        private void BuildContactsPage()
        {
            btnNavContacts = new Button
            {
                Name = "btnNavContacts",
                Text = "Contacts",
                Dock = DockStyle.Top,
                Height = 48
            };
            btnNavContacts.Click += btnNavContacts_Click;
            StyleNavButton(btnNavContacts);

            contactsView = new ContactsView { Dock = DockStyle.Fill, Visible = false };
            panelContent.Controls.Add(contactsView);
        }

        private void ShowContactsView()
        {
            panelQuotationView.Visible = false;
            panelProcurementView.Visible = false;
            spareListView.Visible = false;
            panelPurchaseOrderView.Visible = false;
            panelInvoiceView.Visible = false;
            panelExpenseView.Visible = false;
            CollapseSpareMenu();
            SetActiveNav(btnNavContacts);
            lblPageTitle.Text = "Clients, Vendors & Suppliers";
            lblPageSubtitle.Text = "Keep the details of your clients, vendors and suppliers in one place";
            contactsView.Visible = true;
        }

        // Hides the pages that live in the extra files (contacts, purchase order) when another page is opened.
        private void HideExtraViews()
        {
            if (contactsView != null)
            {
                contactsView.Visible = false;
            }
            if (panelPurchaseOrderView != null)
            {
                panelPurchaseOrderView.Visible = false;
            }
            if (panelInvoiceView != null)
            {
                panelInvoiceView.Visible = false;
            }
            if (panelExpenseView != null)
            {
                panelExpenseView.Visible = false;
            }
        }

        private void btnNavContacts_Click(object sender, EventArgs e)
        {
            ShowContactsView();
        }
    }
}