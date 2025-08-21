using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;


namespace WordFormatter
{
    public partial class Form1 : Form
    {
        Dictionary<string, string> fileMap = new Dictionary<string, string>();


        public Form1()
        {
            InitializeComponent();
        }


        private void listBox1_SelectedIndexChanged(object sender, EventArgs e)
        {
        }

        private void listBox1_DragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
                bool allAreWord = files.All(file =>
                {
                    string ext = Path.GetExtension(file).ToLower();
                    return ext == ".doc" || ext == ".docx";
                });

                e.Effect = allAreWord ? DragDropEffects.Copy : DragDropEffects.None;
            }
            else
            {
                e.Effect = DragDropEffects.None;
            }

        }

        private void listBox1_DragDrop(object sender, DragEventArgs e)
        {
            string[] files = (string[])e.Data.GetData(DataFormats.FileDrop);
            foreach (string file in files)
            {
                string ext = Path.GetExtension(file).ToLower();
                if (ext == ".doc" || ext == ".docx")
                {
                    string fileName = (Path.GetFileName(file));
                    listBox1.Items.Add(fileName);
                    fileMap[fileName] = file;
                }
                else
                {
                    MessageBox.Show("Word 문서만 추가할 수 있어요!", "알림");
                }
            }
        }

        private void button1_Click(object sender, EventArgs e)
        {
            if (listBox1.SelectedItems != null)
            {
                listBox1.Items.Remove(listBox1.SelectedItem);
            }
            else
            {
                MessageBox.Show("삭제할 항목을 선택해 주세요!", "알림");
            }
        }

        private void button2_Click(object sender, EventArgs e)
        {
            if (listBox1.SelectedItem != null)
            {
                string selectedFileName = listBox1.SelectedItem.ToString();

                if (fileMap.ContainsKey(selectedFileName))
                {
                    string fullPath = fileMap[selectedFileName];

                    if (File.Exists(fullPath))
                    {
                        WordHelper helper = new WordHelper();
                        helper.ApplyStyles(fullPath);
                        MessageBox.Show("스타일 적용 완료!");
                    }
                    else
                    {
                        MessageBox.Show("파일이 존재하지 않습니다. 경로를 확인해주세요.");
                    }
                }
                else
                {
                    MessageBox.Show("파일 경로를 찾을 수 없습니다.");
                }
            }
            else
            {
                MessageBox.Show("먼저 리스트박스에서 파일을 선택해주세요.");
            }
        }

    }
}