using System;
using System.Drawing;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // Add / edit / delete dialog for a client, vendor or supplier. The same form is used for all three:
    // when adding, a drop-down chooses which kind the new record is; when editing, the kind is fixed.
    internal class PartyDialog : Form
    {
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color CoralDark = ColorTranslator.FromHtml("#E8644C");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color BlueTint = ColorTranslator.FromHtml("#E4F0F7");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");

        // GSTIN: 2 digit state code, 10 character PAN, entity number, Z, check character
        private static readonly Regex GstPattern = new Regex("^[0-9]{2}[A-Z]{5}[0-9]{4}[A-Z][1-9A-Z]Z[0-9A-Z]$", RegexOptions.Compiled);
        private static readonly Regex PincodePattern = new Regex("^[1-9][0-9]{5}$", RegexOptions.Compiled);
        private static readonly Regex EmailPattern = new Regex(@"^[^@\s]+@[^@\s]+\.[^@\s]+$", RegexOptions.Compiled);
        private static readonly Regex PhonePattern = new Regex(@"^[0-9+\-() ]+$", RegexOptions.Compiled);

        private readonly Party existing;            // null = adding a new record
        private readonly Font fontInput = new Font("Segoe UI", 10F);
        private readonly Font fontLabel = new Font("Segoe UI Semibold", 8.5F);
        private readonly Font fontButton = new Font("Segoe UI Semibold", 9.5F);

        private ComboBox cbKind;
        private Label lblCode;
        private TextBox tbName, tbPhone, tbEmail, tbGst, tbInfo;
        // office address (mandatory)
        private TextBox tbAddress1, tbAddress2, tbDistrict, tbState, tbPincode, tbCountry;
        // mill address (optional)
        private TextBox tbMillAddress1, tbMillAddress2, tbMillDistrict, tbMillState, tbMillPincode, tbMillCountry;
        private Button btnSave, btnCancel, btnDelete;

        // Shows the dialog. Returns true when a record was added, changed or deleted.
        public static bool ShowFor(IWin32Window owner, Party existing)
        {
            using (var dialog = new PartyDialog(existing))
            {
                return dialog.ShowDialog(owner) == DialogResult.OK;
            }
        }

        private PartyDialog(Party existing)
        {
            this.existing = existing;
            BuildUi();
            if (existing != null)
            {
                LoadParty(existing);
            }
            else
            {
                tbCountry.Text = "India";
                tbMillCountry.Text = "India";
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                fontInput.Dispose();
                fontLabel.Dispose();
                fontButton.Dispose();
            }
            base.Dispose(disposing);
        }

        // ==================================================================
        // Layout
        // ==================================================================

        private void BuildUi()
        {
            bool editing = existing != null;
            Text = editing ? "Edit " + PartyKinds.Title(existing.Kind).ToLowerInvariant() : "Add new";
            Font = new Font("Segoe UI", 9F);
            BackColor = Color.White;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            ClientSize = new Size(940, 700);

            // Buttons at the bottom
            var buttons = new Panel { Dock = DockStyle.Bottom, Height = 62, BackColor = Color.White, Padding = new Padding(20, 12, 20, 12) };
            btnSave = NewButton(editing ? "Save changes" : "Save", true);
            btnSave.Dock = DockStyle.Right;
            btnSave.Width = 120;
            btnCancel = NewButton("Cancel", false);
            btnCancel.Dock = DockStyle.Right;
            btnCancel.Width = 90;
            btnDelete = NewButton("Delete", false);
            btnDelete.Dock = DockStyle.Left;
            btnDelete.Width = 90;
            btnDelete.ForeColor = CoralDark;
            btnDelete.FlatAppearance.BorderColor = CoralDark;
            btnDelete.FlatAppearance.MouseOverBackColor = Color.FromArgb(255, 239, 235);
            btnDelete.FlatAppearance.MouseDownBackColor = Color.FromArgb(255, 239, 235);
            btnDelete.Visible = editing;
            btnSave.Click += (s, e) => Save();
            btnCancel.DialogResult = DialogResult.Cancel;
            btnDelete.Click += (s, e) => DeleteRecord();
            // laid out first = on the outside: Save on the far right, then a gap, then Cancel
            buttons.Controls.Add(btnCancel);
            buttons.Controls.Add(new Panel { Dock = DockStyle.Right, Width = 8, BackColor = Color.White });
            buttons.Controls.Add(btnSave);
            buttons.Controls.Add(btnDelete);
            AcceptButton = null;
            CancelButton = btnCancel;

            // Fields
            var tlp = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                Padding = new Padding(20, 16, 20, 0),
                BackColor = Color.White,
                AutoScroll = true
            };
            tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            tlp.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));

            cbKind = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = fontInput,
                FlatStyle = FlatStyle.Standard
            };
            foreach (var kind in PartyKinds.All)
            {
                cbKind.Items.Add(PartyKinds.Title(kind));
            }
            cbKind.SelectedIndex = editing ? Array.IndexOf(PartyKinds.All, existing.Kind) : 0;
            cbKind.Enabled = !editing;      // the kind cannot change after saving: it decides the database and the ID

            lblCode = new Label
            {
                Font = new Font("Segoe UI Semibold", 11F),
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.MiddleLeft,
                Text = editing ? existing.Code : "Assigned when saved"
            };
            if (!editing)
            {
                lblCode.Font = fontInput;
                lblCode.ForeColor = TextMuted;
            }

            tbName = NewInput();
            tbPhone = NewInput();
            tbEmail = NewInput();
            tbAddress1 = NewInput();
            tbAddress2 = NewInput();
            tbDistrict = NewInput();
            tbState = NewInput();
            tbPincode = NewInput();
            tbPincode.MaxLength = 10;
            tbCountry = NewInput();
            tbMillAddress1 = NewInput();
            tbMillAddress2 = NewInput();
            tbMillDistrict = NewInput();
            tbMillState = NewInput();
            tbMillPincode = NewInput();
            tbMillPincode.MaxLength = 10;
            tbMillCountry = NewInput();
            tbGst = NewInput();
            tbGst.CharacterCasing = CharacterCasing.Upper;
            tbGst.MaxLength = 15;
            tbInfo = NewInput();
            tbInfo.Multiline = true;
            tbInfo.AcceptsReturn = true;
            tbInfo.ScrollBars = ScrollBars.Vertical;
            tbInfo.Height = 84;

            AddRow(tlp, Field(editing ? "Type" : "Add as *", cbKind, 54), Field("ID", lblCode, 54));
            AddRow(tlp, Field("Name *", tbName, 54), Field("GST No.", tbGst, 54));
            AddRow(tlp, Field("Phone No. *", tbPhone, 54), Field("Email", tbEmail, 54));

            // the two addresses side by side: office on the left (mandatory), mill on the right (optional)
            var copyOffice = new Button
            {
                Text = "Copy office address",
                Dock = DockStyle.Right,
                Width = 150,
                UseVisualStyleBackColor = false,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = BlueColor,
                Font = new Font("Segoe UI Semibold", 8.5F),
                Cursor = Cursors.Hand
            };
            copyOffice.FlatAppearance.BorderColor = BlueColor;
            copyOffice.FlatAppearance.MouseOverBackColor = BlueTint;
            copyOffice.FlatAppearance.MouseDownBackColor = BlueTint;
            copyOffice.Click += (s, e) =>
            {
                tbMillAddress1.Text = tbAddress1.Text;
                tbMillAddress2.Text = tbAddress2.Text;
                tbMillDistrict.Text = tbDistrict.Text;
                tbMillState.Text = tbState.Text;
                tbMillPincode.Text = tbPincode.Text;
                tbMillCountry.Text = tbCountry.Text;
            };
            var officePanel = BuildAddressPanel("Office address *", true, null,
                tbAddress1, tbAddress2, tbDistrict, tbState, tbPincode, tbCountry, new Padding(0, 6, 12, 0));
            var millPanel = BuildAddressPanel("Mill address (optional)", false, copyOffice,
                tbMillAddress1, tbMillAddress2, tbMillDistrict, tbMillState, tbMillPincode, tbMillCountry, new Padding(12, 6, 0, 0));
            AddRow(tlp, officePanel, millPanel);

            AddRow(tlp, Field("Additional Info (name and phone number of each executive, one per line)", tbInfo, 112), null);

            // The control added last is laid out first (buttons at the bottom, fields fill the rest).
            Controls.Add(tlp);
            Controls.Add(buttons);
        }

        // A heading and the six address fields. The office address has * on its required fields.
        private Panel BuildAddressPanel(string title, bool required, Control headingButton, TextBox line1, TextBox line2,
            TextBox district, TextBox state, TextBox pincode, TextBox country, Padding margin)
        {
            string star = required ? " *" : "";
            var panel = new Panel { Dock = DockStyle.Fill, Margin = margin, Height = 30 + 4 * 58 + 8, BackColor = Color.White };

            var heading = new Panel { Dock = DockStyle.Top, Height = 28, BackColor = Color.White };
            heading.Controls.Add(new Label
            {
                Text = title,
                Dock = DockStyle.Fill,
                Font = new Font("Segoe UI Semibold", 10F),
                ForeColor = BlueColor,
                TextAlign = ContentAlignment.MiddleLeft
            });
            if (headingButton != null)
            {
                heading.Controls.Add(headingButton);
            }

            var inner = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, BackColor = Color.White };
            inner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            inner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            AddRow(inner, Field("Address Line 1" + star, line1, 54), null);
            AddRow(inner, Field("Address Line 2", line2, 54), null);
            AddRow(inner, Field("District" + star, district, 54), Field("State" + star, state, 54));
            AddRow(inner, Field("Pincode" + star, pincode, 54), Field("Country" + star, country, 54));

            panel.Controls.Add(inner);
            panel.Controls.Add(heading);
            return panel;
        }

        private TextBox NewInput()
        {
            return new TextBox
            {
                BorderStyle = BorderStyle.FixedSingle,
                Font = fontInput,
                ForeColor = TextDark,
                BackColor = Color.White,
                MaxLength = 250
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

        // A label above an input in a fixed-height panel.
        private Panel Field(string label, Control input, int height)
        {
            var panel = new Panel { Height = height, Dock = DockStyle.Fill, Margin = new Padding(0, 0, 12, 4), BackColor = Color.White };
            var lbl = new Label
            {
                Text = label,
                Dock = DockStyle.Top,
                Height = 20,
                Font = fontLabel,
                ForeColor = TextMuted,
                TextAlign = ContentAlignment.BottomLeft
            };
            input.Dock = DockStyle.Top;
            panel.Controls.Add(input);
            panel.Controls.Add(lbl);
            return panel;
        }

        // One table row; a field with no partner takes the full width.
        private static void AddRow(TableLayoutPanel tlp, Control left, Control right)
        {
            int row = tlp.RowCount;
            tlp.RowCount = row + 1;
            tlp.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tlp.Controls.Add(left, 0, row);
            if (right == null)
            {
                tlp.SetColumnSpan(left, 2);
            }
            else
            {
                tlp.Controls.Add(right, 1, row);
            }
        }

        // ==================================================================
        // Data
        // ==================================================================

        private void LoadParty(Party p)
        {
            tbName.Text = p.Name;
            tbPhone.Text = p.Phone;
            tbEmail.Text = p.Email;
            tbAddress1.Text = p.AddressLine1;
            tbAddress2.Text = p.AddressLine2;
            tbDistrict.Text = p.District;
            tbState.Text = p.State;
            tbPincode.Text = p.Pincode;
            tbCountry.Text = p.Country;
            tbMillAddress1.Text = p.MillAddressLine1;
            tbMillAddress2.Text = p.MillAddressLine2;
            tbMillDistrict.Text = p.MillDistrict;
            tbMillState.Text = p.MillState;
            tbMillPincode.Text = p.MillPincode;
            tbMillCountry.Text = p.MillCountry.Length > 0 ? p.MillCountry : "India";
            tbGst.Text = p.GstNo;
            tbInfo.Text = p.AdditionalInfo;
        }

        private PartyKind SelectedKind
        {
            get { return existing != null ? existing.Kind : PartyKinds.All[Math.Max(0, cbKind.SelectedIndex)]; }
        }

        private void Warn(string message, Control focus)
        {
            MessageBox.Show(this, message, "Please check", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            if (focus != null)
            {
                focus.Focus();
            }
        }

        // Checks one address. The office address is always required; the mill address only when something is typed in it.
        private bool CheckAddress(string name, TextBox line1, TextBox line2, TextBox district, TextBox state, TextBox pincode, TextBox country, bool required)
        {
            bool entered = required || new[] { line1, line2, district, state, pincode }.Any(t => t.Text.Trim().Length > 0);
            if (!entered)
            {
                return true;
            }
            if (line1.Text.Trim().Length == 0) { Warn("Please enter Address Line 1 of the " + name + ".", line1); return false; }
            if (district.Text.Trim().Length == 0) { Warn("Please enter the District of the " + name + ".", district); return false; }
            if (state.Text.Trim().Length == 0) { Warn("Please enter the State of the " + name + ".", state); return false; }
            if (pincode.Text.Trim().Length == 0) { Warn("Please enter the Pincode of the " + name + ".", pincode); return false; }
            if (country.Text.Trim().Length == 0) { Warn("Please enter the Country of the " + name + ".", country); return false; }

            bool india = string.Equals(country.Text.Trim(), "India", StringComparison.OrdinalIgnoreCase);
            if (india && !PincodePattern.IsMatch(pincode.Text.Trim()))
            {
                Warn("An Indian pincode has 6 digits, for example 600001 (" + name + ").", pincode);
                return false;
            }
            return true;
        }

        // Checks the inputs. Returns the record to save, or null (after telling the user what is wrong).
        private Party ReadAndValidate()
        {
            var name = tbName.Text.Trim();
            var phone = tbPhone.Text.Trim();
            var email = tbEmail.Text.Trim();
            var gst = tbGst.Text.Trim().ToUpperInvariant();

            if (name.Length == 0)
            {
                Warn("Please enter the Name.", tbName);
                return null;
            }
            if (phone.Length == 0)
            {
                Warn("Please enter the Phone No.", tbPhone);
                return null;
            }
            if (!PhonePattern.IsMatch(phone) || phone.Count(char.IsDigit) < 7 || phone.Count(char.IsDigit) > 15)
            {
                Warn("The Phone No. should have 7 to 15 digits. Only digits, spaces and + - ( ) are allowed.", tbPhone);
                return null;
            }
            if (email.Length > 0 && !EmailPattern.IsMatch(email))
            {
                Warn("The Email address does not look right. Example: name@company.com", tbEmail);
                return null;
            }
            var pincode = tbPincode.Text.Trim();
            var country = tbCountry.Text.Trim();
            if (!CheckAddress("office address", tbAddress1, tbAddress2, tbDistrict, tbState, tbPincode, tbCountry, true))
            {
                return null;
            }
            // the mill address is optional, but when anything is entered it has to be complete
            bool millEntered = new[] { tbMillAddress1, tbMillAddress2, tbMillDistrict, tbMillState, tbMillPincode }
                .Any(t => t.Text.Trim().Length > 0);
            if (!CheckAddress("mill address", tbMillAddress1, tbMillAddress2, tbMillDistrict, tbMillState, tbMillPincode, tbMillCountry, false))
            {
                return null;
            }
            if (gst.Length > 0 && !GstPattern.IsMatch(gst))
            {
                Warn("The GST No. should be 15 characters, for example 33ABCDE1234F1Z5.", tbGst);
                return null;
            }

            return new Party
            {
                Id = existing != null ? existing.Id : 0,
                Kind = SelectedKind,
                Name = name,
                Phone = phone,
                Email = email,
                AddressLine1 = tbAddress1.Text.Trim(),
                AddressLine2 = tbAddress2.Text.Trim(),
                District = tbDistrict.Text.Trim(),
                State = tbState.Text.Trim(),
                Pincode = pincode,
                Country = country,
                MillAddressLine1 = millEntered ? tbMillAddress1.Text.Trim() : "",
                MillAddressLine2 = millEntered ? tbMillAddress2.Text.Trim() : "",
                MillDistrict = millEntered ? tbMillDistrict.Text.Trim() : "",
                MillState = millEntered ? tbMillState.Text.Trim() : "",
                MillPincode = millEntered ? tbMillPincode.Text.Trim() : "",
                MillCountry = millEntered ? tbMillCountry.Text.Trim() : "",
                GstNo = gst,
                AdditionalInfo = tbInfo.Text.Trim()
            };
        }

        private void Save()
        {
            var party = ReadAndValidate();
            if (party == null)
            {
                return;
            }

            try
            {
                var repo = new PartyRepository(party.Kind);
                repo.EnsureDatabase();
                if (repo.NameExists(party.Name, party.Id))
                {
                    Warn("A " + PartyKinds.Title(party.Kind).ToLowerInvariant() + " named \"" + party.Name + "\" already exists.", tbName);
                    return;
                }

                if (existing == null)
                {
                    party.Id = repo.Insert(party);
                    MessageBox.Show(this, PartyKinds.Title(party.Kind) + " added with ID " + party.Code + ".", "Saved",
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
                else
                {
                    repo.Update(party);
                }
                DialogResult = DialogResult.OK;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Could not save:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void DeleteRecord()
        {
            if (existing == null)
            {
                return;
            }
            var answer = MessageBox.Show(this,
                "Delete " + existing.Name + " (" + existing.Code + ") permanently?\n\nThis cannot be undone.",
                "Confirm delete", MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2);
            if (answer != DialogResult.Yes)
            {
                return;
            }

            try
            {
                new PartyRepository(existing.Kind).Delete(existing.Id);
                DialogResult = DialogResult.OK;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "Could not delete:\n" + ex.Message, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }
}