using System;
using System.Collections.Generic;
using System.Windows.Forms;

namespace OfficeItemTransfer.Forms
{
    public partial class FileNameForm : Form
    {
        //public DialogResult Result { get; private set; }
        public string FileName { get; private set; }

        public FileNameForm()
        {
            InitializeComponent();
            DialogResult = DialogResult.Cancel;
        }



        public FileNameForm( IList<string> dataList )
        {
            InitializeComponent();

            DialogResult = DialogResult.Cancel;

            DataGridViewRow dataGridViewRow = new DataGridViewRow();
            foreach( var item in dataList )
            {
                DataGridViewTextBoxColumn dataGridViewTextBoxColumn = new DataGridViewTextBoxColumn();
                dataGridViewTextBoxColumn.ReadOnly = true;
                this.dataControl.Columns.Add( dataGridViewTextBoxColumn );
                DataGridViewTextBoxCell dataGridViewCell = new DataGridViewTextBoxCell();
                dataGridViewCell.Value = item;
                dataGridViewRow.Cells.Add( dataGridViewCell );
            }

            dataControl.Rows.Add( dataGridViewRow );

            this.dataControl.CellClick += ( s, e ) =>
            {
                if( dataControl.CurrentCell != null )
                {
                    this.textBoxFileName.Text += dataControl.CurrentCell.Value.ToString();
                }

            };

        }

        internal class ListViewEx : ListView
        {
            public ListViewEx()
            {
                this.KeyUp += ListViewEx_KeyUp;
            }

            private void ListViewEx_KeyUp( object sender, KeyEventArgs e )
            {
            }
        }

        private void buttonAccept_Click( object sender, EventArgs e )
        {
            DialogResult = DialogResult.OK;
            FileName = textBoxFileName.Text;
        }

        private void buttonCancel_Click( object sender, EventArgs e )
        {
            DialogResult = DialogResult.Cancel;
            this.Close();
        }

        private void textBoxFileName_TextChanged( object sender, EventArgs e )
        {
            //if( !string.IsNullOrEmpty( textBoxFileName.Text ) )
            if( textBoxFileName.Text.Length > 0 )
                buttonAccept.Enabled = true;
            else
                buttonAccept.Enabled = false;

        }
    }
}
