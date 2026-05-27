using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Data.SqlClient;
using System.Configuration;

namespace customer_infomation
{
    public partial class Form1 : Form
    {
        private string connectionString;
        int selectedId = 0;

        public Form1()
        {
            InitializeComponent();
            // Try to read connection string from configuration. If not found, disable DB features.
            try
            {
                var csSetting = ConfigurationManager.ConnectionStrings["CustomerDbConnection"];
                if (csSetting == null || string.IsNullOrWhiteSpace(csSetting.ConnectionString))
                {
                    MessageBox.Show("Connection string 'CustomerDbConnection' not found in App.config. Database features will be disabled.");
                    connectionString = null;
                }
                else
                {
                    connectionString = csSetting.ConnectionString;
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error reading connection string: " + ex.Message);
                connectionString = null;
            }

            // If we have a connection string, load database-driven data.
            if (!string.IsNullOrWhiteSpace(connectionString))
            {
                DisplayData();
                loadDataCustomerType();
                loadDataAccountType();
            }
            else
            {
                // Disable buttons that require DB access to avoid runtime errors
                button1.Enabled = false; // Add
                button2.Enabled = false; // Delete
                button3.Enabled = false; // Update
                button4.Enabled = false; // Load Data
            }
            dataGridView1.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            
            // Wire up event handlers if they aren't already wired in Designer
            button1.Click += Button1_Click; // Add
            button2.Click += Button2_Click; // Delete
            button3.Click += Button3_Click; // Update
            button4.Click += Button4_Click; // Load Data
            button5.Click += Button5_Click; // Clear
            button6.Click += Button6_Click; // Close
            
            dataGridView1.CellClick += DataGridView1_CellClick;
        }

        private void DisplayData()
        {
            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    string sql = "select cusId, cusName, cusType, cusAddress, cusPosition, cusIdNo, cusPhoneNo, cusCompany, accNumber, accType, accPinCode from tblcustomerinfo";
                    SqlDataAdapter da = new SqlDataAdapter(sql, con);
                    DataTable dt = new DataTable();
                    da.Fill(dt);

                    if (dt.Rows.Count > 0)
                    {
                        dataGridView1.DataSource = dt;
                        dataGridView1.ClearSelection();
                        FormatDataGridView();
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error loading data: " + ex.Message);
            }
        }

        private void FormatDataGridView()
        {
            // Update grid safely: only modify columns that exist
            Action<string, string, int?> apply = (colName, header, width) =>
            {
                if (dataGridView1.Columns.Contains(colName))
                {
                    if (header != null) dataGridView1.Columns[colName].HeaderText = header;
                    if (width.HasValue) dataGridView1.Columns[colName].Width = width.Value;
                }
            };

            apply("cusId", null, null);
            if (dataGridView1.Columns.Contains("cusId"))
                dataGridView1.Columns["cusId"].Visible = false;

            apply("cusName", "Customer Name", 150);
            apply("cusType", "Customer Type", 130);
            apply("cusAddress", "Address", 200);
            apply("cusPosition", "Position", 100);
            apply("cusIdNo", "Identify Id", 120);
            apply("cusPhoneNo", "Contact Number", 120);
            apply("cusCompany", "Company Name", 120);
            apply("accNumber", "Account Number", 120);
            apply("accType", "Account Type", 120);
            apply("accPinCode", "Code Security", 160);
        }

        private void LoadComboBoxData(string query, ComboBox comboBox, string displayMember)
        {
            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    con.Open();
                    SqlDataAdapter da = new SqlDataAdapter(query, con);
                    DataTable dt = new DataTable();
                    da.Fill(dt);

                    if (dt.Rows.Count > 0)
                    {
                        comboBox.DisplayMember = displayMember;
                        comboBox.ValueMember = displayMember;
                        comboBox.DataSource = dt;
                    }
                    else
                    {
                        comboBox.DataSource = null;
                        comboBox.Items.Clear();
                        comboBox.Text = string.Empty;
                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error loading data for {comboBox.Name}: " + ex.Message);
            }
        }

        private void loadDataCustomerType()
        {
            LoadComboBoxData("SELECT cusTypeName FROM tblcustomerType", comboBox1, "cusTypeName");
        }

        private void loadDataAccountType()
        {
            LoadComboBoxData("SELECT AccountTypeName FROM tblaccounttype", comboBox2, "AccountTypeName");
        }

        private void Button1_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrWhiteSpace(textBox1.Text))
            {
                MessageBox.Show("Customer Name is required!");
                return;
            }

            try
            {
                using (SqlConnection con = new SqlConnection(connectionString))
                {
                    string query = @"INSERT INTO tblcustomerinfo (cusName, cusType, cusPosition, cusIdNo, cusPhoneNo, cusCompany, cusAddress, accNumber, accType, accPinCode) 
                                     VALUES (@CusName, @CusType, @CusPosition, @CusIdNo, @CusPhone, @CusCompany, @CusAddress, @AccNumber, @AccType, @AccPin)";
                    using (SqlCommand cmd = new SqlCommand(query, con))
                    {
                        cmd.Parameters.AddWithValue("@CusName", textBox1.Text);
                        cmd.Parameters.AddWithValue("@CusType", comboBox1.Text);
                        cmd.Parameters.AddWithValue("@CusPosition", textBox3.Text);
                        cmd.Parameters.AddWithValue("@CusIdNo", textBox4.Text);
                        cmd.Parameters.AddWithValue("@CusPhone", textBox5.Text);
                        cmd.Parameters.AddWithValue("@CusCompany", textBox6.Text);
                        cmd.Parameters.AddWithValue("@CusAddress", textBox7.Text);
                        cmd.Parameters.AddWithValue("@AccNumber", textBox8.Text);
                        cmd.Parameters.AddWithValue("@AccType", comboBox2.Text);
                        cmd.Parameters.AddWithValue("@AccPin", textBox10.Text);
                        
                        con.Open();
                        cmd.ExecuteNonQuery();
                        MessageBox.Show("Record added successfully.");
                    }
                }
                ClearFields();
                DisplayData();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error inserting data: " + ex.Message);
            }
        }

        private void Button2_Click(object sender, EventArgs e)
        {
            if (selectedId > 0)
            {
                if (MessageBox.Show("Are you sure you want to delete this record?", "Delete", MessageBoxButtons.YesNo) == DialogResult.Yes)
                {
                    try
                    {
                        using (SqlConnection con = new SqlConnection(connectionString))
                        {
                            string query = "DELETE FROM tblcustomerinfo WHERE cusId = @Id";
                            using (SqlCommand cmd = new SqlCommand(query, con))
                            {
                                cmd.Parameters.AddWithValue("@Id", selectedId);
                                con.Open();
                                cmd.ExecuteNonQuery();
                                MessageBox.Show("Record deleted successfully.");
                            }
                        }
                        ClearFields();
                        DisplayData();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error deleting data: " + ex.Message);
                    }
                }
            }
            else
            {
                MessageBox.Show("Please select a valid row to delete.");
            }
        }

        private void Button3_Click(object sender, EventArgs e)
        {
            if (selectedId > 0)
            {
                try
                {
                    using (SqlConnection con = new SqlConnection(connectionString))
                    {
                        string query = @"UPDATE tblcustomerinfo SET cusName=@CusName, cusType=@CusType, cusPosition=@CusPosition, cusIdNo=@CusIdNo, 
                                         cusPhoneNo=@CusPhone, cusCompany=@CusCompany, cusAddress=@CusAddress, accNumber=@AccNumber, accType=@AccType, accPinCode=@AccPin 
                                         WHERE cusId = @Id";
                        using (SqlCommand cmd = new SqlCommand(query, con))
                        {
                            cmd.Parameters.AddWithValue("@CusName", textBox1.Text);
                            cmd.Parameters.AddWithValue("@CusType", comboBox1.Text);
                            cmd.Parameters.AddWithValue("@CusPosition", textBox3.Text);
                            cmd.Parameters.AddWithValue("@CusIdNo", textBox4.Text);
                            cmd.Parameters.AddWithValue("@CusPhone", textBox5.Text);
                            cmd.Parameters.AddWithValue("@CusCompany", textBox6.Text);
                            cmd.Parameters.AddWithValue("@CusAddress", textBox7.Text);
                            cmd.Parameters.AddWithValue("@AccNumber", textBox8.Text);
                            cmd.Parameters.AddWithValue("@AccType", comboBox2.Text);
                            cmd.Parameters.AddWithValue("@AccPin", textBox10.Text);
                            cmd.Parameters.AddWithValue("@Id", selectedId);
                            
                            con.Open();
                            cmd.ExecuteNonQuery();
                            MessageBox.Show("Record updated successfully.");
                        }
                    }
                    ClearFields();
                    DisplayData();
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error updating data: " + ex.Message);
                }
            }
            else
            {
                MessageBox.Show("Please select a valid row to update.");
            }
        }

        private void Button4_Click(object sender, EventArgs e)
        {
            DisplayData();
        }

        private void Button5_Click(object sender, EventArgs e)
        {
            ClearFields();
        }

        private void Button6_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void DataGridView1_CellClick(object sender, DataGridViewCellEventArgs e)
        {
            if (e.RowIndex >= 0 && e.RowIndex < dataGridView1.Rows.Count)
            {
                DataGridViewRow row = dataGridView1.Rows[e.RowIndex];
                if(row.Cells["cusId"].Value != null && int.TryParse(row.Cells["cusId"].Value.ToString(), out int id))
                {
                    selectedId = id;
                    textBox1.Text = row.Cells["cusName"].Value?.ToString();
                    comboBox1.Text = row.Cells["cusType"].Value?.ToString();
                    textBox3.Text = row.Cells["cusPosition"].Value?.ToString();
                    textBox4.Text = row.Cells["cusIdNo"].Value?.ToString();
                    textBox5.Text = row.Cells["cusPhoneNo"].Value?.ToString();
                    textBox6.Text = row.Cells["cusCompany"].Value?.ToString();
                    textBox7.Text = row.Cells["cusAddress"].Value?.ToString();
                    textBox8.Text = row.Cells["accNumber"].Value?.ToString();
                    comboBox2.Text = row.Cells["accType"].Value?.ToString();
                    textBox10.Text = row.Cells["accPinCode"].Value?.ToString();
                }
            }
        }

        private void ClearFields()
        {
            textBox1.Clear();
            textBox3.Clear();
            textBox4.Clear();
            textBox5.Clear();
            textBox6.Clear();
            textBox7.Clear();
            textBox8.Clear();
            textBox10.Clear();
            selectedId = 0;
            
            if (comboBox1.Items.Count > 0) comboBox1.SelectedIndex = 0;
            if (comboBox2.Items.Count > 0) comboBox2.SelectedIndex = 0;
        }

        private void label1_Click(object sender, EventArgs e)
        {
        }

        private void label5_Click(object sender, EventArgs e)
        {
        }

        private void label8_Click(object sender, EventArgs e)
        {
        }
    }
}
