using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using System.Windows.Navigation;
using System.Windows.Shapes;
using WpfApp1;
using Word = Microsoft.Office.Interop.Word;

namespace lab3
{
    /// <summary>
    /// Логика взаимодействия для MainWindow.xaml
    /// </summary>
    public partial class MainWindow : Window
    {
        private PaymentsBaseEntities _context = new PaymentsBaseEntities();
        
        public MainWindow()
        {
            InitializeComponent();
        }

        private void BtnExportToWord_OnClick(object sender, RoutedEventArgs e)
        {
            var allUsers = _context.User.ToList();
            var allCategories = _context.Category.ToList();
            
            var application = new Word.Application();
            
            Word.Document doc = application.Documents.Add();

            foreach (var user in allUsers)
            {
                Word.Paragraph usParagraph = doc.Paragraphs.Add();
                Word.Range usRange = usParagraph.Range;
                usRange.Text = user.FIO;
                //usParagraph.set_Style("Title");
                usRange.InsertParagraphAfter();

                Word.Paragraph tableParagraph = doc.Paragraphs.Add();
                Word.Range tableRange = tableParagraph.Range;
                Word.Table paymentsTable = doc.Tables.Add(tableRange, allCategories.Count()+1, 3);
                paymentsTable.Borders.InsideLineStyle = paymentsTable.Borders.OutsideLineStyle = Word.WdLineStyle.wdLineStyleSingle;
                paymentsTable.Range.Cells.VerticalAlignment = Word.WdCellVerticalAlignment.wdCellAlignVerticalCenter;

                Word.Range cellRange;

                cellRange = paymentsTable.Cell(1, 1).Range;
                cellRange.Text = "Иконка";
                cellRange = paymentsTable.Cell(1, 2).Range;
                cellRange.Text = "Категория";
                cellRange = paymentsTable.Cell(1, 3).Range;
                cellRange.Text = "Сумма расходов";

                paymentsTable.Rows[1].Range.Bold = 1;
                paymentsTable.Rows[1].Range.ParagraphFormat.Alignment =
                    Word.WdParagraphAlignment.wdAlignParagraphCenter;

                for (int i = 0; i < allCategories.Count(); i++)
                {
                    var currentCategory = allCategories[i];
                    
                    cellRange = paymentsTable.Cell(i + 2, 1).Range;
                    //Word.InlineShape imgShape =
                    //    cellRange.InlineShapes.AddPicture(AppDomain.CurrentDomain.BaseDirectory + "..\\..\\" +
                    //                                      currentCategory.Icon);
                    //imgShape.Width = imgShape.Height = 40;
                    cellRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                    cellRange = paymentsTable.Cell(i + 2, 2).Range;
                    cellRange.Text = currentCategory.Name;
                    
                    cellRange = paymentsTable.Cell(i + 2, 3).Range;
                    cellRange.Text = user.Payment.ToList().Where(p => p.Category == currentCategory).Sum(p => p.Num * p.Price).ToString("N2") + " руб.";
                }

                Payment maxPayment = user.Payment
                    .OrderByDescending(p => p.Price * p.Num).FirstOrDefault();
                if (maxPayment != null)
                {
                    Word.Paragraph maxPaymentParagraph = doc.Paragraphs.Add();
                    Word.Range maxPaymentRange = maxPaymentParagraph.Range;
                    maxPaymentRange.Text =
                        $"Самый дорогостоящий платеж = {maxPayment.Name} за {(maxPayment.Price * maxPayment.Num).ToString("N2")} " +
                        $" руб. от {maxPayment.Date.ToString("dd.MM.yyyy HH:mm")}";
                    maxPaymentParagraph.set_Style("Intense Quote");
                    maxPaymentRange.Font.Color = Word.WdColor.wdColorDarkRed;
                    maxPaymentRange.InsertParagraphAfter();
                }

                if (user != allUsers.LastOrDefault())
                {
                    doc.Words.Last.InsertBreak(Word.WdBreakType.wdPageBreak);
                }
                
                application.Visible = true;

                doc.SaveAs2(@"D:\Soslo.docx");
                doc.SaveAs2(@"D:\Soslo.pdf", Word.WdSaveFormat.wdFormatPDF);
            }
        }
    }
}
