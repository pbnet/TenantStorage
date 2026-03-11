using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows.Forms;

namespace TenantStorage
{
    public partial class Form1 : Form
    {
        private readonly Dictionary<string, decimal> _skuMultipliers = new()
        {
            ["SharePoint Online OneDrive Basic USL"] = 0.5m,
            ["Visio Online Plan 1/2"] = 0.5m,
            ["SharePoint Online OneDrive Basic P2 USL"] = 0.5m,
            ["Microsoft Teams Essentials"] = 0.5m,
            ["Microsoft Teams EEA"] = 0.5m,
            ["SharePoint Online OneDrive Standard USL"] = 0.5m,
            ["Microsoft 365 Apps for enterprise"] = 0.5m,

            ["SharePoint Online Standard USL"] = 10m,
            ["Microsoft Teams Exploratory Trial"] = 10m,
            ["Project Plan 1 / Planner Plan 1"] = 10m,
            ["Office 365 E1, E2"] = 10m,
            ["Dynamics 365 Project Operations Attach (36 mo.)"] = 10m,
            ["Dynamics 365 Project Operations (36 mo.)"] = 10m,
            ["OneDrive for Business Plan 1"] = 10m,
            ["M365 Business Premium"] = 10m,
            ["Microsoft 365 Business Standard"] = 10m,
            ["Dynamics 365 Unified Operations Plan"] = 10m,
            ["SharePoint Online Enterprise USL"] = 10m,
            ["Office 365 E3/E5"] = 10m,
            ["Dynamics Customer Engagement Plan"] = 10m,
            ["Dynamics 365 Plan"] = 10m,
            ["Dynamics 365 Team Members"] = 10m,
            ["Microsoft 365 E3/E5"] = 10m,
            ["Planner and Project Plan 3/5"] = 10m,
            ["Dynamics 365 Customer Service Enterprise"] = 10m,
            ["Dynamics 365 Sales Enterprise Edition"] = 10m,
            ["Dynamics 365 Case Management"] = 10m,
            ["Dynamics 365 Sales Premium"] = 10m,
            ["SharePoint (Plan 2)"] = 10m,
            ["Project Online Essentials"] = 10m,

            ["SharePoint Online Add-On Storage SSL"] = 1m,
            ["Office 365 Extra File Storage"] = 1m
        };

        private DataGridView dataGridView1 = null!;
        private CheckBox checkBoxBase = null!;
        private Label labelGB = null!;
        private Label labelTB = null!;
        private Button buttonCalculate = null!;
        private Button buttonReset = null!;
        private MenuStrip menuStrip1 = null!;
        private ToolStripMenuItem fileMenu = null!;
        private ToolStripMenuItem aboutMenu = null!;
        private ToolStripMenuItem exitMenu = null!;

        public Form1()
        {
            InitializeComponent();
            BuildMenu();
            BuildUi();
            LoadLicenses();
            CalculateTotals();
        }

        private void BuildMenu()
        {
            menuStrip1 = new MenuStrip();

            fileMenu = new ToolStripMenuItem("File");
            aboutMenu = new ToolStripMenuItem("About");
            exitMenu = new ToolStripMenuItem("Exit");

            aboutMenu.Click += ShowAboutDialog;
            exitMenu.Click += (s, e) => Close();

            fileMenu.DropDownItems.Add(aboutMenu);
            fileMenu.DropDownItems.Add(new ToolStripSeparator());
            fileMenu.DropDownItems.Add(exitMenu);

            menuStrip1.Items.Add(fileMenu);

            MainMenuStrip = menuStrip1;
            Controls.Add(menuStrip1);
        }

        private void BuildUi()
        {
            Text = "Tenant Storage Calculator";

            try
            {
                string iconPath = Path.Combine(Application.StartupPath, "tenantstorage.ico");
                if (File.Exists(iconPath))
                {
                    Icon = new Icon(iconPath);
                }
            }
            catch
            {
            }

            StartPosition = FormStartPosition.CenterScreen;
            Width = 1200;
            Height = 800;
            MinimumSize = new Size(900, 600);

            var titleLabel = new Label
            {
                Text = "Tenant Storage Calculator",
                Font = new Font("Segoe UI", 16, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(15, 40)
            };
            Controls.Add(titleLabel);

            var subtitleLabel = new Label
            {
                Text = "Enter license counts and calculate total tenant storage.",
                AutoSize = true,
                Location = new Point(18, 75)
            };
            Controls.Add(subtitleLabel);

            dataGridView1 = new DataGridView
            {
                Name = "dataGridView1",
                Location = new Point(15, 105),
                Size = new Size(1140, 535),
                Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
                RowHeadersVisible = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect
            };

            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colLicense",
                HeaderText = "License",
                ReadOnly = true
            });

            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colCount",
                HeaderText = "Count"
            });

            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colGB",
                HeaderText = "GB per License",
                ReadOnly = true
            });

            dataGridView1.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "colTotal",
                HeaderText = "Total GB",
                ReadOnly = true
            });

            dataGridView1.CellEndEdit += dataGridView1_CellEndEdit;
            Controls.Add(dataGridView1);

            checkBoxBase = new CheckBox
            {
                Name = "checkBoxBase",
                Text = "Include 1 TB base storage",
                AutoSize = true,
                Checked = true,
                Location = new Point(15, 655),
                Anchor = AnchorStyles.Left | AnchorStyles.Bottom
            };
            checkBoxBase.CheckedChanged += (s, e) => CalculateTotals();
            Controls.Add(checkBoxBase);

            buttonCalculate = new Button
            {
                Name = "buttonCalculate",
                Text = "Calculate",
                Width = 120,
                Height = 32,
                Location = new Point(250, 650),
                Anchor = AnchorStyles.Left | AnchorStyles.Bottom
            };
            buttonCalculate.Click += (s, e) => CalculateTotals();
            Controls.Add(buttonCalculate);

            buttonReset = new Button
            {
                Name = "buttonReset",
                Text = "Reset",
                Width = 120,
                Height = 32,
                Location = new Point(380, 650),
                Anchor = AnchorStyles.Left | AnchorStyles.Bottom
            };
            buttonReset.Click += buttonReset_Click;
            Controls.Add(buttonReset);

            labelGB = new Label
            {
                Name = "labelGB",
                Text = "Total GB: 0.00",
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(15, 700),
                Anchor = AnchorStyles.Left | AnchorStyles.Bottom
            };
            Controls.Add(labelGB);

            labelTB = new Label
            {
                Name = "labelTB",
                Text = "Total TB: 0.00",
                Font = new Font("Segoe UI", 10, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(15, 725),
                Anchor = AnchorStyles.Left | AnchorStyles.Bottom
            };
            Controls.Add(labelTB);
        }

        private void LoadLicenses()
        {
            dataGridView1.Rows.Clear();

            foreach (var lic in _skuMultipliers.OrderBy(x => x.Key, StringComparer.OrdinalIgnoreCase))
            {
                dataGridView1.Rows.Add(
                    lic.Key,
                    "0",
                    lic.Value.ToString("N2", CultureInfo.InvariantCulture),
                    "0.00"
                );
            }
        }

        private void dataGridView1_CellEndEdit(object? sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0)
            {
                CalculateTotals();
            }
        }

        private void buttonReset_Click(object? sender, EventArgs e)
        {
            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                row.Cells["colCount"].Value = "0";
                row.Cells["colTotal"].Value = "0.00";
            }

            checkBoxBase.Checked = true;
            CalculateTotals();
        }

        private void CalculateTotals()
        {
            decimal totalGb = 0m;

            foreach (DataGridViewRow row in dataGridView1.Rows)
            {
                string countText = row.Cells["colCount"].Value?.ToString() ?? "0";
                string gbText = row.Cells["colGB"].Value?.ToString() ?? "0";

                if (!int.TryParse(countText, out int count) || count < 0)
                {
                    count = 0;
                    row.Cells["colCount"].Value = "0";
                }

                if (!decimal.TryParse(gbText, NumberStyles.Any, CultureInfo.InvariantCulture, out decimal multiplier))
                {
                    multiplier = 0m;
                }

                decimal rowTotal = count * multiplier;
                row.Cells["colTotal"].Value = rowTotal.ToString("N2", CultureInfo.InvariantCulture);

                totalGb += rowTotal;
            }

            if (checkBoxBase.Checked)
            {
                totalGb += 1024m;
            }

            labelGB.Text = $"Total GB: {totalGb:N2}";
            labelTB.Text = $"Total TB: {(totalGb / 1024m):N2}";
        }

        private void ShowAboutDialog(object? sender, EventArgs e)
        {
            string product = GetAssemblyAttribute<AssemblyProductAttribute>()?.Product
                             ?? "Tenant Storage Calculator";

            string version = Assembly.GetExecutingAssembly().GetName().Version?.ToString(3)
                             ?? "1.0.0";

            string copyright = GetAssemblyAttribute<AssemblyCopyrightAttribute>()?.Copyright
                               ?? "© 2026 Andrei Emilian Rachita";

            using Form about = new Form
            {
                Text = "About",
                Width = 430,
                Height = 250,
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog,
                MaximizeBox = false,
                MinimizeBox = false,
                ShowInTaskbar = false,
                Icon = this.Icon
            };

            PictureBox iconBox = new PictureBox
            {
                Size = new Size(64, 64),
                Location = new Point(20, 35),
                SizeMode = PictureBoxSizeMode.StretchImage
            };

            if (this.Icon != null)
            {
                iconBox.Image = this.Icon.ToBitmap();
            }

            Label text = new Label
            {
                AutoSize = true,
                Location = new Point(110, 35),
                Text =
                    $"{product}\r\n" +
                    $"Version {version}\r\n\r\n" +
                    $"by Andrei Emilian Rachita\r\n" +
                    $"andrei@rachita.net\r\n\r\n" +
                    $"{copyright}"
            };

            LinkLabel emailLink = new LinkLabel
            {
                AutoSize = true,
                Location = new Point(110, 110),
                Text = "andrei@rachita.net"
            };
            emailLink.LinkClicked += (s, args) =>
            {
                try
                {
                    Process.Start(new ProcessStartInfo
                    {
                        FileName = "mailto:andrei@rachita.net",
                        UseShellExecute = true
                    });
                }
                catch
                {
                }
            };

            Button ok = new Button
            {
                Text = "OK",
                Width = 80,
                Location = new Point(165, 170),
                DialogResult = DialogResult.OK
            };

            about.Controls.Add(iconBox);
            about.Controls.Add(text);
            about.Controls.Add(emailLink);
            about.Controls.Add(ok);
            about.AcceptButton = ok;

            about.ShowDialog(this);
        }

        private static T? GetAssemblyAttribute<T>() where T : Attribute
        {
            return Assembly.GetExecutingAssembly().GetCustomAttribute<T>();
        }
    }
}