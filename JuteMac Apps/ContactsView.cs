using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace JuteMac_Apps
{
    // The "Contacts" page: clients, vendors and suppliers shown as cards, one collapsible section for each kind,
    // alphabetical by name. A pencil on every card edits (or deletes) the record, and the "Add new" button
    // in the corner adds a new one. Built in code, in the same style as the rest of the dashboard.
    public class ContactsView : UserControl
    {
        private static readonly Color Coral = ColorTranslator.FromHtml("#FF7E68");
        private static readonly Color CoralDark = ColorTranslator.FromHtml("#E8644C");
        private static readonly Color BlueColor = ColorTranslator.FromHtml("#07689F");
        private static readonly Color BlueDark = ColorTranslator.FromHtml("#055583");
        private static readonly Color AppBack = ColorTranslator.FromHtml("#F2F5F8");
        private static readonly Color CardBorder = ColorTranslator.FromHtml("#DDE5EC");
        private static readonly Color TextDark = ColorTranslator.FromHtml("#1E2B37");
        private static readonly Color TextMuted = ColorTranslator.FromHtml("#667888");

        private const int CardGap = 14;
        private const int MinCardWidth = 250;
        private const int CardHeight = 112;
        private const int HeaderHeight = 42;
        private const int SectionGap = 10;
        private const int Margin2 = 4;

        // One section of the page (clients, vendors or suppliers)
        private class Section
        {
            public PartyKind Kind;
            public SectionHeader Header;
            public Label EmptyNote;
            public List<PartyCard> Cards = new List<PartyCard>();
            public bool Collapsed;
            public int Count;
        }

        private readonly List<Section> sections = new List<Section>();
        private readonly Panel scroll;
        private readonly Panel canvas;
        private readonly FloatingAddButton fab;
        private readonly ToolTip tips = new ToolTip();
        private bool errorShown;

        public ContactsView()
        {
            Dock = DockStyle.Fill;
            BackColor = AppBack;
            DoubleBuffered = true;

            scroll = new Panel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = AppBack };
            canvas = new Panel { Location = new Point(0, 0), BackColor = AppBack };
            scroll.Controls.Add(canvas);
            Controls.Add(scroll);

            foreach (var kind in PartyKinds.All)
            {
                var section = new Section { Kind = kind };
                section.Header = new SectionHeader { Text = PartyKinds.Plural(kind) };
                var captured = section;
                section.Header.Toggled += (s, e) =>
                {
                    captured.Collapsed = !captured.Collapsed;
                    captured.Header.Collapsed = captured.Collapsed;
                    LayoutCanvas();
                };
                section.EmptyNote = new Label
                {
                    AutoSize = false,
                    Height = 30,
                    Font = new Font("Segoe UI", 9.5F),
                    ForeColor = TextMuted,
                    TextAlign = ContentAlignment.MiddleLeft,
                    Text = "No " + PartyKinds.Plural(kind).ToLowerInvariant() + " yet. Click the + button to add one."
                };
                canvas.Controls.Add(section.Header);
                canvas.Controls.Add(section.EmptyNote);
                sections.Add(section);
            }

            // The floating add button is added last so it sits above the cards (z-order), in the bottom right corner.
            fab = new FloatingAddButton();
            fab.Click += (s, e) => AddNew();
            tips.SetToolTip(fab, "Add a new client, vendor or supplier");
            Controls.Add(fab);
            fab.BringToFront();

            scroll.Resize += (s, e) => LayoutCanvas();
            Resize += (s, e) => PlaceFab();
            PlaceFab();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                tips.Dispose();
            }
            base.Dispose(disposing);
        }

        // Reloads the cards every time the page is shown.
        protected override void OnVisibleChanged(EventArgs e)
        {
            base.OnVisibleChanged(e);
            if (Visible && !DesignMode)
            {
                Reload();
            }
        }

        private void PlaceFab()
        {
            fab.Location = new Point(Math.Max(0, Width - fab.Width - 32), Math.Max(0, Height - fab.Height - 28));
            fab.BringToFront();
        }

        // ==================================================================
        // Data
        // ==================================================================

        private void Reload()
        {
            var problems = new List<string>();
            canvas.SuspendLayout();
            foreach (var section in sections)
            {
                foreach (var old in section.Cards)
                {
                    canvas.Controls.Remove(old);
                    old.Dispose();
                }
                section.Cards.Clear();

                List<Party> items;
                try
                {
                    var repo = new PartyRepository(section.Kind);
                    repo.EnsureDatabase();
                    items = repo.GetAll();                  // alphabetical by name
                }
                catch (Exception ex)
                {
                    items = new List<Party>();
                    problems.Add(PartyKinds.Plural(section.Kind) + ": " + ex.Message);
                }

                section.Count = items.Count;
                foreach (var party in items)
                {
                    var card = new PartyCard(party);
                    card.EditRequested += (s, e) => Edit(((PartyCard)s).Party);
                    canvas.Controls.Add(card);
                    section.Cards.Add(card);
                }
            }
            canvas.ResumeLayout(false);
            LayoutCanvas();
            PlaceFab();

            if (problems.Count > 0 && !errorShown)
            {
                errorShown = true;
                MessageBox.Show("The contacts could not be opened:\n\n" + string.Join("\n", problems) +
                    "\n\nFolder: " + SpareListRepository.DbFolder, "Database", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            else if (problems.Count == 0)
            {
                errorShown = false;
            }
        }

        private void AddNew()
        {
            if (PartyDialog.ShowFor(FindForm(), null))
            {
                Reload();
            }
        }

        private void Edit(Party party)
        {
            if (PartyDialog.ShowFor(FindForm(), party))
            {
                Reload();
            }
        }

        // ==================================================================
        // Layout
        // ==================================================================

        // Places the headers and the cards. Cards share the width: as many per row as fit (four on a wide screen).
        private void LayoutCanvas()
        {
            int width = Math.Max(MinCardWidth, scroll.ClientSize.Width);
            int columns = Math.Max(1, (width - Margin2 * 2 + CardGap) / (MinCardWidth + CardGap));
            int cardWidth = (width - Margin2 * 2 - CardGap * (columns - 1)) / columns;

            canvas.SuspendLayout();
            int y = Margin2;
            foreach (var section in sections)
            {
                section.Header.Location = new Point(Margin2, y);
                section.Header.Collapsed = section.Collapsed;
                y += HeaderHeight;

                bool showCards = !section.Collapsed;
                section.EmptyNote.Visible = showCards && section.Cards.Count == 0;
                if (section.EmptyNote.Visible)
                {
                    section.EmptyNote.SetBounds(Margin2 + 6, y, width - Margin2 * 2, section.EmptyNote.Height);
                    y += section.EmptyNote.Height;
                }

                // Cards in a row are as tall as the tallest one in that row, so wrapped text is always fully shown.
                for (int start = 0; start < section.Cards.Count; start += columns)
                {
                    int count = Math.Min(columns, section.Cards.Count - start);
                    int rowHeight = CardHeight;
                    for (int i = 0; i < count; i++)
                    {
                        rowHeight = Math.Max(rowHeight, section.Cards[start + i].PreferredHeight(cardWidth));
                    }
                    for (int i = 0; i < count; i++)
                    {
                        var card = section.Cards[start + i];
                        card.Visible = showCards;
                        card.SetBounds(Margin2 + i * (cardWidth + CardGap), y, cardWidth, rowHeight);
                    }
                    if (showCards)
                    {
                        y += rowHeight + CardGap;
                    }
                }
                y += SectionGap;
            }

            // leave room under the last card so the Add new button never hides it
            y += 80;
            canvas.SetBounds(0, 0, width, y);
            canvas.ResumeLayout(false);
        }

        // ==================================================================
        // Controls
        // ==================================================================

        // "Clients v" - a heading in the theme font with a triangle that collapses or expands the section.
        private class SectionHeader : Control
        {
            private readonly Font font = new Font("Segoe UI Semibold", 13F);
            private bool hover;
            private bool collapsed;

            public event EventHandler Toggled;

            public bool Collapsed
            {
                get { return collapsed; }
                set
                {
                    if (collapsed != value)
                    {
                        collapsed = value;
                        Invalidate();
                    }
                }
            }

            public SectionHeader()
            {
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
                Cursor = Cursors.Hand;
                Height = HeaderHeight;
                BackColor = AppBack;
            }

            public override string Text
            {
                get { return base.Text; }
                set
                {
                    base.Text = value;
                    Width = TextRenderer.MeasureText(value ?? "", font).Width + 44;
                    Invalidate();
                }
            }

            protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
            protected override void OnMouseLeave(EventArgs e) { hover = false; Invalidate(); base.OnMouseLeave(e); }

            protected override void OnClick(EventArgs e)
            {
                base.OnClick(e);
                var handler = Toggled;
                if (handler != null)
                {
                    handler(this, EventArgs.Empty);
                }
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.Clear(BackColor);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                var color = hover ? BlueDark : BlueColor;

                var textSize = TextRenderer.MeasureText(g, Text, font);
                TextRenderer.DrawText(g, Text, font, new Point(0, (Height - textSize.Height) / 2), color, TextFormatFlags.NoPadding);

                int x = textSize.Width + 10;
                int cy = Height / 2;
                var points = collapsed
                    ? new[] { new Point(x, cy - 7), new Point(x, cy + 7), new Point(x + 12, cy) }               // pointing right
                    : new[] { new Point(x, cy - 5), new Point(x + 14, cy - 5), new Point(x + 7, cy + 7) };      // pointing down
                using (var brush = new SolidBrush(hover ? CoralDark : Coral))
                {
                    g.FillPolygon(brush, points);
                }
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing)
                {
                    font.Dispose();
                }
                base.Dispose(disposing);
            }
        }

        // One contact: coloured initial, name, phone and state, with an edit pencil in the corner.
        // The text wraps onto more lines when it is long, and the card grows to show all of it.
        private class PartyCard : Control
        {
            private const int AvatarX = 12;
            private const int AvatarSize = 64;
            private const int Pad = 14;
            private const int LineGap = 8;
            private const int IconColumn = 26;
            private const int PencilReserve = 34;
            private const int MinBodyHeight = 107;

            private const TextFormatFlags WrapFlags =
                TextFormatFlags.WordBreak | TextFormatFlags.NoPadding | TextFormatFlags.Left | TextFormatFlags.Top;

            private readonly Font fontName = new Font("Segoe UI Semibold", 10.5F);
            private readonly Font fontText = new Font("Segoe UI", 9.5F);
            private readonly Font fontInitial = new Font("Segoe UI Semibold", 24F);
            private readonly Font fontSymbol = new Font("Segoe UI Symbol", 10F);
            private bool overPencil;
            private bool hover;

            public Party Party { get; private set; }
            public event EventHandler EditRequested;

            public PartyCard(Party party)
            {
                Party = party;
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                         ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                BackColor = AppBack;
            }

            // Heights of the three wrapped text blocks for a card of the given width.
            private struct TextLayout
            {
                public int NameHeight, PhoneHeight, StateHeight;
                public int TextX, TextWidth;
                public int BodyHeight;      // height the card needs (without the shadow strip)
            }

            private string StateText
            {
                get { return Party.State.Length > 0 ? Party.State : "-"; }
            }

            private TextLayout MeasureText(int cardWidth)
            {
                var layout = new TextLayout();
                int bodyWidth = cardWidth - 5;
                layout.TextX = AvatarX + AvatarSize + 14 + IconColumn;
                layout.TextWidth = Math.Max(40, bodyWidth - 10 - layout.TextX);

                layout.NameHeight = Math.Max(22, TextRenderer.MeasureText(Party.Name, fontName, new Size(layout.TextWidth, 10000), WrapFlags).Height);
                layout.PhoneHeight = Math.Max(22, TextRenderer.MeasureText(Party.Phone, fontText, new Size(layout.TextWidth, 10000), WrapFlags).Height);
                // the pencil sits in the bottom right corner, so the last block stays clear of it
                layout.StateHeight = Math.Max(22, TextRenderer.MeasureText(StateText, fontText, new Size(layout.TextWidth - PencilReserve, 10000), WrapFlags).Height);

                int content = Pad + layout.NameHeight + LineGap + layout.PhoneHeight + LineGap + layout.StateHeight + Pad;
                layout.BodyHeight = Math.Max(MinBodyHeight, content);
                return layout;
            }

            // Height (including the shadow strip) this card needs at this width.
            public int PreferredHeight(int cardWidth)
            {
                return MeasureText(cardWidth).BodyHeight + 5;
            }

            private Rectangle Body
            {
                get { return new Rectangle(0, 0, Width - 5, Height - 5); }
            }

            private Rectangle PencilRect
            {
                get { return new Rectangle(Body.Right - 34, Body.Bottom - 32, 28, 26); }
            }

            private void RaiseEdit()
            {
                var handler = EditRequested;
                if (handler != null)
                {
                    handler(this, EventArgs.Empty);
                }
            }

            protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }

            protected override void OnMouseLeave(EventArgs e)
            {
                hover = false;
                overPencil = false;
                Cursor = Cursors.Default;
                Invalidate();
                base.OnMouseLeave(e);
            }

            protected override void OnMouseMove(MouseEventArgs e)
            {
                bool now = PencilRect.Contains(e.Location);
                if (now != overPencil)
                {
                    overPencil = now;
                    Cursor = now ? Cursors.Hand : Cursors.Default;
                    Invalidate();
                }
                base.OnMouseMove(e);
            }

            protected override void OnMouseClick(MouseEventArgs e)
            {
                base.OnMouseClick(e);
                if (e.Button == MouseButtons.Left && PencilRect.Contains(e.Location))
                {
                    RaiseEdit();
                }
            }

            protected override void OnMouseDoubleClick(MouseEventArgs e)
            {
                base.OnMouseDoubleClick(e);
                if (e.Button == MouseButtons.Left && !PencilRect.Contains(e.Location))
                {
                    RaiseEdit();
                }
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.Clear(BackColor);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                var body = Body;
                var layout = MeasureText(Width);

                // soft shadow
                using (var path = RoundRect(new Rectangle(body.X + 1, body.Y + 3, body.Width, body.Height), 8))
                using (var shadow = new SolidBrush(Color.FromArgb(hover ? 40 : 26, 30, 43, 55)))
                {
                    g.FillPath(shadow, path);
                }
                // card
                using (var path = RoundRect(body, 8))
                using (var fill = new SolidBrush(Color.White))
                using (var border = new Pen(hover ? Coral : CardBorder))
                {
                    g.FillPath(fill, path);
                    g.DrawPath(border, path);
                }

                // coloured initial
                var avatar = new Rectangle(AvatarX, (body.Height - AvatarSize) / 2, AvatarSize, AvatarSize);
                using (var path = RoundRect(avatar, 10))
                using (var fill = new SolidBrush(Coral))
                {
                    g.FillPath(fill, path);
                }
                var initial = Party.Name.Length > 0 ? char.ToUpperInvariant(Party.Name[0]).ToString() : "?";
                TextRenderer.DrawText(g, initial, fontInitial, avatar, Color.White,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);

                // name, phone and state, each wrapped; the icon stays at the first line of its block
                int iconX = avatar.Right + 14;
                int y = Pad;

                DrawNameIcon(g, iconX, y + 5);
                TextRenderer.DrawText(g, Party.Name, fontName, new Rectangle(layout.TextX, y, layout.TextWidth, layout.NameHeight), TextDark, WrapFlags);
                y += layout.NameHeight + LineGap;

                TextRenderer.DrawText(g, "\u260E", fontSymbol, new Point(iconX - 1, y + 2), Coral, TextFormatFlags.NoPadding);
                TextRenderer.DrawText(g, Party.Phone, fontText, new Rectangle(layout.TextX, y, layout.TextWidth, layout.PhoneHeight), TextMuted, WrapFlags);
                y += layout.PhoneHeight + LineGap;

                DrawStateIcon(g, iconX + 1, y + 5);
                TextRenderer.DrawText(g, StateText, fontText,
                    new Rectangle(layout.TextX, y, layout.TextWidth - PencilReserve, layout.StateHeight), TextMuted, WrapFlags);

                // edit pencil in the corner
                TextRenderer.DrawText(g, "\u270E", fontSymbol, PencilRect, overPencil ? CoralDark : Coral,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }

            // a small card outline
            private static void DrawNameIcon(Graphics g, int x, int y)
            {
                using (var pen = new Pen(Coral, 1.4F))
                {
                    g.DrawRectangle(pen, x, y, 13, 9);
                    g.DrawLine(pen, x + 2, y + 4, x + 10, y + 4);
                }
            }

            // a small navigation arrow
            private static void DrawStateIcon(Graphics g, int x, int y)
            {
                using (var brush = new SolidBrush(Coral))
                {
                    g.FillPolygon(brush, new[]
                    {
                        new Point(x + 6, y), new Point(x + 12, y + 14), new Point(x + 6, y + 10), new Point(x, y + 14)
                    });
                }
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing)
                {
                    fontName.Dispose();
                    fontText.Dispose();
                    fontInitial.Dispose();
                    fontSymbol.Dispose();
                }
                base.Dispose(disposing);
            }
        }

        // The "+ Add new" button that floats in the corner above the cards: a coral pill with a raised edge.
        private class FloatingAddButton : Control
        {
            private const int ButtonWidth = 142;
            private const int ButtonHeight = 48;
            private const int RaisedEdge = 3;
            private readonly Font font = new Font("Segoe UI Semibold", 10.5F);
            private bool hover;
            private bool pressed;

            public FloatingAddButton()
            {
                SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint |
                         ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
                Size = new Size(ButtonWidth, ButtonHeight);
                Cursor = Cursors.Hand;
                BackColor = AppBack;
                UpdateRegion();
            }

            private void UpdateRegion()
            {
                using (var path = RoundRect(new Rectangle(0, 0, Width, Height), Height / 2 - 1))
                {
                    Region = new Region(path);      // only the pill takes clicks and paints
                }
            }

            protected override void OnResize(EventArgs e)
            {
                base.OnResize(e);
                UpdateRegion();
            }

            protected override void OnMouseEnter(EventArgs e) { hover = true; Invalidate(); base.OnMouseEnter(e); }
            protected override void OnMouseLeave(EventArgs e) { hover = false; pressed = false; Invalidate(); base.OnMouseLeave(e); }
            protected override void OnMouseDown(MouseEventArgs e) { pressed = true; Invalidate(); base.OnMouseDown(e); }
            protected override void OnMouseUp(MouseEventArgs e) { pressed = false; Invalidate(); base.OnMouseUp(e); }

            protected override void OnPaint(PaintEventArgs e)
            {
                var g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;

                // darker underside = the raised edge; the face sits 3px lower while the button is pressed
                g.Clear(Color.FromArgb(205, 84, 62));
                int lift = pressed ? RaisedEdge : 0;
                var face = new Rectangle(0, lift, Width, Height - RaisedEdge);

                var top = hover ? Color.FromArgb(255, 150, 130) : Coral;
                var bottom = hover ? Coral : CoralDark;
                using (var path = RoundRect(face, face.Height / 2))
                using (var brush = new LinearGradientBrush(face, top, bottom, 90F))
                {
                    g.FillPath(brush, path);
                }

                // white plus inside a ring, then the label
                int cy = face.Top + face.Height / 2;
                int cx = 28;
                using (var ring = new Pen(Color.FromArgb(150, 255, 255, 255), 1.6F))
                using (var plus = new Pen(Color.White, 2.6F))
                {
                    plus.StartCap = LineCap.Round;
                    plus.EndCap = LineCap.Round;
                    g.DrawEllipse(ring, cx - 11, cy - 11, 22, 22);
                    g.DrawLine(plus, cx - 5, cy, cx + 5, cy);
                    g.DrawLine(plus, cx, cy - 5, cx, cy + 5);
                }
                TextRenderer.DrawText(g, "Add new", font, new Rectangle(46, face.Top, Width - 46 - 10, face.Height), Color.White,
                    TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }

            protected override void Dispose(bool disposing)
            {
                if (disposing)
                {
                    font.Dispose();
                }
                base.Dispose(disposing);
            }
        }

        private static GraphicsPath RoundRect(Rectangle r, int radius)
        {
            int d = radius * 2;
            var path = new GraphicsPath();
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}