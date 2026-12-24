using System;
using System.Drawing;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The order of the sidebar menu and the Purchase Order page (see PurchaseOrderView.cs).
    // Menu order, top to bottom: Contacts, Spare List (with its categories), Quotation, Purchase Order, Invoice, Expense Tracker, Procurement.
    public partial class Form1
    {
        private Button btnNavPurchaseOrder;
        private PurchaseOrderView panelPurchaseOrderView;
        private Button btnNavInvoice;
        private Button btnNavExpense;
        private ExpenseView panelExpenseView;      // the Expense Tracker page (see ExpenseView.cs)
        private InvoiceView panelInvoiceView;   // the Invoice page (see InvoiceView.cs)

        private void BuildPurchaseOrderPage()
        {
            btnNavPurchaseOrder = new Button
            {
                Name = "btnNavPurchaseOrder",
                Text = "Purchase Order",
                Dock = DockStyle.Top,
                Height = 48
            };
            btnNavPurchaseOrder.Click += btnNavPurchaseOrder_Click;
            StyleNavButton(btnNavPurchaseOrder);

            panelPurchaseOrderView = new PurchaseOrderView { Visible = false };
            panelContent.Controls.Add(panelPurchaseOrderView);

            btnNavInvoice = new Button
            {
                Name = "btnNavInvoice",
                Text = "Invoice",
                Dock = DockStyle.Top,
                Height = 48
            };
            btnNavInvoice.Click += btnNavInvoice_Click;
            StyleNavButton(btnNavInvoice);

            panelInvoiceView = new InvoiceView { Visible = false };
            panelContent.Controls.Add(panelInvoiceView);

            btnNavExpense = new Button
            {
                Name = "btnNavExpense",
                Text = "Expense Tracker",
                Dock = DockStyle.Top,
                Height = 48
            };
            btnNavExpense.Click += btnNavExpense_Click;
            StyleNavButton(btnNavExpense);

            panelExpenseView = new ExpenseView { Visible = false };
            panelContent.Controls.Add(panelExpenseView);
        }

        // Puts the sidebar controls in their final order. A docked control that was added later is placed first,
        // so adding them bottom-to-top gives: logo, Contacts, Spare List, its categories, Quotation, Purchase Order, Invoice, Expense Tracker, Procurement.
        private void ArrangeSidebar()
        {
            panelSidebar.SuspendLayout();
            panelSidebar.Controls.Add(lblSidebarFooter);
            panelSidebar.Controls.Add(btnNavProcurement);
            panelSidebar.Controls.Add(btnNavExpense);
            panelSidebar.Controls.Add(btnNavInvoice);
            panelSidebar.Controls.Add(btnNavPurchaseOrder);
            panelSidebar.Controls.Add(btnNavQuotation);
            panelSidebar.Controls.Add(panelSpareSub);
            panelSidebar.Controls.Add(btnNavSpareList);
            panelSidebar.Controls.Add(btnNavContacts);
            panelSidebar.Controls.Add(picLogo);
            panelSidebar.ResumeLayout(true);
        }

        private void ShowPurchaseOrderView()
        {
            panelQuotationView.Visible = false;
            panelProcurementView.Visible = false;
            spareListView.Visible = false;
            contactsView.Visible = false;
            panelInvoiceView.Visible = false;
            panelExpenseView.Visible = false;
            CollapseSpareMenu();
            panelPurchaseOrderView.Visible = true;
            SetActiveNav(btnNavPurchaseOrder);
            lblPageTitle.Text = "Purchase Order";
            lblPageSubtitle.Text = "Track the purchase orders received from clients and what is still pending";
        }

        private void btnNavPurchaseOrder_Click(object sender, EventArgs e)
        {
            ShowPurchaseOrderView();
        }

        private void ShowInvoiceView()
        {
            panelQuotationView.Visible = false;
            panelProcurementView.Visible = false;
            spareListView.Visible = false;
            contactsView.Visible = false;
            panelPurchaseOrderView.Visible = false;
            panelExpenseView.Visible = false;
            CollapseSpareMenu();
            panelInvoiceView.Visible = true;
            SetActiveNav(btnNavInvoice);
            lblPageTitle.Text = "Invoice";
            lblPageSubtitle.Text = "Generate invoices, delivery challans and packing lists from dispatched purchase order items";
        }

        private void btnNavInvoice_Click(object sender, EventArgs e)
        {
            ShowInvoiceView();
        }

        private void ShowExpenseView()
        {
            panelQuotationView.Visible = false;
            panelProcurementView.Visible = false;
            spareListView.Visible = false;
            contactsView.Visible = false;
            panelPurchaseOrderView.Visible = false;
            panelInvoiceView.Visible = false;
            CollapseSpareMenu();
            panelExpenseView.Visible = true;
            SetActiveNav(btnNavExpense);
            lblPageTitle.Text = "Expense Tracker";
            lblPageSubtitle.Text = "Record the money received and spent, and see the balance for the dates you choose";
        }

        private void btnNavExpense_Click(object sender, EventArgs e)
        {
            ShowExpenseView();
        }
    }
}