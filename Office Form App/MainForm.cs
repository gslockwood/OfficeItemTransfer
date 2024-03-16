using System;
using System.ComponentModel;
using System.Media;
using System.Windows.Forms;

namespace Office_Form_App
{
    public partial class MainForm : Form
    {
        private bool hardClose;

        public MainForm( string[] args )
        {
            InitializeComponent();

            textBox1.Focus();
            //textBox1.GotFocus += ( s, ee ) =>
            //{
            //    System.Diagnostics.Debug.WriteLine( "textBox1.GotFocus" );
            //};


            if( args != null && args.Length > 0 )
                this.Text += ( " - " + args[0] );

        }

        private void buttonClear_Click( object sender, EventArgs e )
        {
            foreach( Control control in this.panel.Controls )
                if( control is TextBox )
                    control.Text = string.Empty;

            textBox1.Focus();

        }

        private void buttonSpecial_Click( object sender, EventArgs e )
        {
            textBoxSpecial.Text = "Clicked!";
        }

        protected override void OnClosing( CancelEventArgs e )
        {
            SystemSounds.Beep.Play();
            //new SoundPlayer( SystemSound.).Play();//PlaySync
            if( !hardClose )
            {
                using( FileDialog fileDialog = new SaveFileDialog() )
                {
                    fileDialog.InitialDirectory = @"C:\Users\george s. lockwood\OneDrive\Documents\Excel2Word";
                    fileDialog.Filter = "Word files (*.do?x)|*.do?x|All files (*.*)|*.*";
                    fileDialog.FilterIndex = 1;
                    fileDialog.RestoreDirectory = true;

                    if( fileDialog.ShowDialog() == DialogResult.OK )
                    {
                        SystemSounds.Exclamation.Play();
                        // presumably save the file here
                        System.Diagnostics.Debug.WriteLine( string.Format( "adsf |{0}|", fileDialog.FileName ) );

                    }
                    else
                    {
                        e.Cancel = true;
                    }
                }

            }

            base.OnClosing( e );
            //
        }

        private void buttonClose_Click( object sender, EventArgs e )
        {
            hardClose = true;
            this.Close();
        }

        private void MainForm_Shown( object sender, EventArgs e )
        {
            textBox1.Focus();
        }
    }
}
