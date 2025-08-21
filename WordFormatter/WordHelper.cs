
using Microsoft.Office.Interop.Word;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Word = Microsoft.Office.Interop.Word;

namespace WordFormatter
{
    internal class WordHelper
    {
        public void ApplyStyles(string filePath)
        {
            var app = new Word.Application();
            var doc = app.Documents.Open(filePath);

            foreach(Word.Paragraph para in doc.Paragraphs)
            {
                string text = para.Range.Text.Trim();

                if(text.StartsWith("제목: "))
                {
                    para.Range.Font.Size = 20;
                    para.Range.Font.Bold = 2;
                }
                else if(text.StartsWith("소제목: "))
                {
                    para.Range.Font.Size = 15;
                    para.Range.Font.Bold = 1;
                }
                else
                {
                    para.Range.Font.Size = 10;
                    para.Range.Font.Bold = 1;
                }
            }
            doc.Save();
            doc.Close();
            app.Quit();

        }
    }
}
