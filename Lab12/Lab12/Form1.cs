using System;
using System.Windows.Forms;
using Word = Microsoft.Office.Interop.Word;

namespace Lab12
{
    public partial class Form1 : Form
    {
        // Змінні для керування Word
        Word.Application wordApp = null;
        Word.Document doc = null;

        public Form1()
        {
            InitializeComponent();
            this.Text = "Лабораторна 12";
            // Підписуємося на подію закриття форми, щоб вбити процес Ворда
            this.FormClosed += Form1_FormClosed;
        }

        // Кнопка "Створити документ"
        private void btnCreate_Click(object sender, EventArgs e)
        {
            // Шлях до шаблону
            string templatePath = @"D:\memo.docx";

            try
            {
                // Запускаємо фоновий процес Word
                wordApp = new Word.Application();

                Object templatePathObj = templatePath;
                Object missingObj = System.Reflection.Missing.Value;

                // Створюємо новий документ за шаблону
                doc = wordApp.Documents.Add(ref templatePathObj, ref missingObj, ref missingObj, ref missingObj);
                doc.Activate();

                // Програма шукає ці мітки в тексті Ворда і замінює їх на текст із полів
                ReplaceWordStub("<To>", txtTo.Text, doc);
                ReplaceWordStub("<From>", txtFrom.Text, doc);
                ReplaceWordStub("<Theme>", txtTheme.Text, doc);
                ReplaceWordStub("<Body>", txtBody.Text, doc);

                // Вікно для збереження файлу
                using (SaveFileDialog sfd = new SaveFileDialog())
                {
                    sfd.Filter = "Word Document (*.docx)|*.docx";
                    sfd.Title = "Зберегти готову службову записку";
                    sfd.FileName = "Моя_Службова_Записка.docx";

                    if (sfd.ShowDialog() == DialogResult.OK)
                    {
                        // Зберігаємо за вказаним користувачем шляхом
                        doc.SaveAs2(sfd.FileName);
                        MessageBox.Show("Документ успішно створено та збережено!", "Успіх", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                }

                // Показуємо готовий документ 
                wordApp.Visible = true;
            }
            catch (Exception ex)
            {
                MessageBox.Show("Помилка: " + ex.Message, "Помилка", MessageBoxButtons.OK, MessageBoxIcon.Error);
                CleanUpWord();
            }
        }

        private void ReplaceWordStub(string stubToReplace, string text, Word.Document wordDocument)
        {
            var range = wordDocument.Content;
            range.Find.ClearFormatting();
            // Шукаємо мітку і замінюємо її на наш текст з форми
            range.Find.Execute(FindText: stubToReplace, ReplaceWith: text, Replace: Word.WdReplace.wdReplaceAll);
        }

        private void Form1_FormClosed(object sender, FormClosedEventArgs e)
        {
            CleanUpWord();
        }

        private void CleanUpWord()
        {
            // Закриваємо документ без збереження змін
            if (doc != null)
            {
                doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                doc = null;
            }
            // Закриваємо сам процес Word
            if (wordApp != null)
            {
                wordApp.Quit();
                wordApp = null;
            }
        }
    }
}