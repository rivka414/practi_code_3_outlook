
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;
using System;
using System.IO;
using System.Windows.Forms;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookDraftsApp
{
    public class MainForm : System.Windows.Forms.Form
    {
        private System.Windows.Forms.TextBox subjectBox, recipientsBox, bodyBox, attachmentBox;
        private System.Windows.Forms.Button sendButton, browseButton;

        [STAThread]
        static void Main()
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
        }

        public MainForm()
        {
            this.Text = "צור טיוטות ב-Outlook";
            this.Width = 600;
            this.Height = 400;

            System.Windows.Forms.Label subjectLabel = new System.Windows.Forms.Label() { Text = "נושא:", Top = 20, Left = 20, Width = 100 };
            subjectBox = new System.Windows.Forms.TextBox() { Top = 20, Left = 130, Width = 400 };

            System.Windows.Forms.Label recipientsLabel = new System.Windows.Forms.Label() { Text = "נמענים (פסיק מופרד):", Top = 60, Left = 20, Width = 150 };
            recipientsBox = new System.Windows.Forms.TextBox() { Top = 60, Left = 180, Width = 350 };

            System.Windows.Forms.Label bodyLabel = new System.Windows.Forms.Label() { Text = "גוף ההודעה:", Top = 100, Left = 20, Width = 100 };
            bodyBox = new System.Windows.Forms.TextBox() { Top = 100, Left = 130, Width = 400, Height = 120, Multiline = true };

            System.Windows.Forms.Label attachmentLabel = new System.Windows.Forms.Label() { Text = "קובץ מצורף:", Top = 230, Left = 20, Width = 100 };
            attachmentBox = new System.Windows.Forms.TextBox() { Top = 230, Left = 130, Width = 300 };
            browseButton = new System.Windows.Forms.Button() { Text = "בחר קובץ", Top = 230, Left = 440 };
            browseButton.Click += BrowseButton_Click;

            sendButton = new System.Windows.Forms.Button() { Text = "צור טיוטות ב-Outlook", Top = 280, Left = 200, Width = 200 };
            sendButton.Click += SendButton_Click;

            this.Controls.Add(subjectLabel);
            this.Controls.Add(subjectBox);
            this.Controls.Add(recipientsLabel);
            this.Controls.Add(recipientsBox);
            this.Controls.Add(bodyLabel);
            this.Controls.Add(bodyBox);
            this.Controls.Add(attachmentLabel);
            this.Controls.Add(attachmentBox);
            this.Controls.Add(browseButton);
            this.Controls.Add(sendButton);
        }

        private void BrowseButton_Click(object sender, EventArgs e)
        {
            System.Windows.Forms.OpenFileDialog ofd = new System.Windows.Forms.OpenFileDialog();
            if (ofd.ShowDialog() == System.Windows.Forms.DialogResult.OK)
            {
                attachmentBox.Text = ofd.FileName;
            }
        }

        private void SendButton_Click(object sender, EventArgs e)
        {
            string subject = subjectBox.Text;
            string body = bodyBox.Text;
            string attachment = attachmentBox.Text;
            string[] recipients = recipientsBox.Text.Split(',');

            try
            {
                Outlook.Application outlookApp = new Outlook.Application();

                foreach (string email in recipients)
                {
                    Outlook.MailItem mail = (Outlook.MailItem)outlookApp.CreateItem(Outlook.OlItemType.olMailItem);
                    mail.Subject = subject;
                    mail.Body = body;
                    mail.To = email.Trim();

                    if (!string.IsNullOrEmpty(attachment) && File.Exists(attachment))
                        mail.Attachments.Add(Path.GetFullPath(attachment));

                    mail.Display(); // פותח את הטיוטה
                }

                System.Windows.Forms.MessageBox.Show("✅ טיוטות נוצרו בהצלחה!");
            }
            catch (Exception ex)
            {
                System.Windows.Forms.MessageBox.Show("❌ שגיאה: " + ex.Message);
            }
        }
    }
}

