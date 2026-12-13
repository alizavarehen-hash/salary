using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.IO;

namespace kkk___محاسبه_حقوق
{

    public partial class frmSalary : Form
    {
        /////////////////  متغیر ها   ////////////////////

        double salary;           // حقوق
        double salaryTax;        // مالیات بر حقوق
        double payeTax;           // مبلغ بیمه پایه
        double takmiliTax;        // مبلغ بیمه تکمیلی


        public frmSalary()
        {
            InitializeComponent();

        }

        private void btnExit_Click(object sender, EventArgs e)   /////    خروج //////////////////////////////////
        {
            Application.Exit();
        }

        private void btnClear_Click(object sender, EventArgs e)      ///// پاک کردن  /////////////////////////////
        {
            txtName.Clear();
            txtFamily.Text = "";
            txtCodeMeli.Clear();
            radMale.Checked = true;
            radSingle.Checked = true;
            cboChild.SelectedIndex = 0;
            cboBimePaye.SelectedIndex = 0;
            txtSalary.Text = "";
            txtSalaryTax.Text = "";
            txtPayeTax.Text = "";
            lstReport.Items.Clear();
            txtName.Focus();
            chkTakmili.Checked = false;
            txtTakmiliTax.Clear();
            takmiliTax = 0;
            btnCompute.Enabled = false;
           
        }

        private void txtCodeMeli_TextChanged(object sender, EventArgs e)
        {
            if (txtCodeMeli.Text == "99999999999")
            {
                picKarmandan.Image = Image.FromFile("pictures\\ahpf.png");
            }
        }
        //////////////////////////////////////////////////////////      محاسبه و نمایش  ///////////////////////////////////
        private void btnCompute_Click(object sender, EventArgs e)


        {

            salary = Convert.ToDouble(txtSalary.Text);

            if (salary <= 20000000)
            {
                salaryTax = 0.00;
                txtSalaryTax.Text = salaryTax.ToString();     //    نمایش مالیات بر حقوق 

            }
            if (salary > 20000000 && salary <= 200000000)
            {
                salaryTax = salary * 0.1;
                txtSalaryTax.Text = salaryTax.ToString();     // نمایش مالیات بر حقوق 
            }
            if (salary > 200000000)
            {
                salaryTax = salary * 0.2;
                txtSalaryTax.Text = salaryTax.ToString();     // نمایش مالیات بر حقوق 
            }



            /////////////////////////////////////////////// محاسبه و نمایش بیمه پایه   //////////////////////////////////////
            {
                if (cboBimePaye.SelectedIndex == 0)         //// خدمات درمانی
                {
                    payeTax = salary * 0.10;

                }
                if (cboBimePaye.SelectedIndex == 1)       //// تامین اجتماعی 
                {
                    payeTax = salary * 0.07;

                }

                if (cboBimePaye.SelectedIndex == 2)    //// نیروهای مسلح  
                {

                    payeTax = salary * 0.05;
                }

                txtPayeTax.Text = payeTax.ToString();     // نمایش مبلغ بیمه پایه 


            }


            ///////////////////////////////////////////// محاسبه و نمایش مبلغ بیمه تکمیلی  ///////////////////////////////////


            ///////////  محاسبه برای پرسنل مجرد یا متاهل سابق  ////////////
            {
                if (radSingle.Checked == true && chkTakmili.Checked == true && cboChild.SelectedIndex == 0)    // مجرد یا متاهل سابق بدون فرزند ، خانواده 1 نفره
                    takmiliTax = 1800000;
                if (radSingle.Checked == true && chkTakmili.Checked == true && cboChild.SelectedIndex == 1)    // مجرد یا متاهل سابق با یک فرزند ، خانواده 2 نفره
                    takmiliTax = 1800000 * 2;
                if (radSingle.Checked == true && chkTakmili.Checked == true && cboChild.SelectedIndex == 2)    // مجرد یا متاهل سابق با دو فرزند ، خانواده 3 نفره
                    takmiliTax = 1800000 * 3;
                if (radSingle.Checked == true && chkTakmili.Checked == true && cboChild.SelectedIndex == 3)    //  مجرد یا متاهل سابق با سه فرزند ، خانواده 4 نفره و بیشتر
                    takmiliTax = 1800000 * 4;

                /////////////    محاسبه برای پرسنل متاهل   /////////// 

                if (radMarried.Checked == true && cboChild.SelectedIndex == 0)    // متاهل بدون فرزند ، خانواده 2 نفره
                    takmiliTax = 1800000 * 2;
                if (radMarried.Checked == true && cboChild.SelectedIndex == 1)     // متاهل با یک فرزند ، خانواده 3 نفره
                    takmiliTax = 1800000 * 3;
                if (radMarried.Checked == true && cboChild.SelectedIndex == 2)      // متاهل با دو فرزند ، خانواده 4 نفره
                    takmiliTax = 1800000 * 4;
                if (radMarried.Checked == true && cboChild.SelectedIndex == 3)      // متاهل با سه فرزند یا بیشتر ، خانواده 5 نفره و بیشتر
                    takmiliTax = 1800000 * 5;

                txtTakmiliTax.Text = takmiliTax.ToString();        //   نمایش مبلغ بیمه تکمیلی  

                ////////////////////////////////////////////       گـــــزارش حقــــوق خالـــص    //////////////////////////////////////////////
                lstReport.Items.Clear();
                lstReport.Items.Add("گزارش جزییات محاسبه حقوق خالص : ");
                lstReport.Items.Add("                                 ");
               // lstReport.Items.Add();
                lstReport.Items.Add("نــام" + " " + " و " +"نـام خانوادگـی" + " :     " + txtName.Text  + " " + txtFamily.Text  );
                lstReport.Items.Add("کــد ملـــی    :" + txtCodeMeli.Text);
                lstReport.Items.Add("                                 ");
                lstReport.Items.Add("حــقوق" + "  :        " + salary);
                lstReport.Items.Add("                                 ");
                lstReport.Items.Add(" کسورات" + " : ");
                lstReport.Items.Add("مالیات بر حقوق" + "   :      " + salaryTax  );
                lstReport.Items.Add("مبلغ بیـمه پایه" + "   :      " + payeTax      );
                lstReport.Items.Add("مبلغ بیمه تکمیلی" + " :      " + takmiliTax );
                lstReport.Items.Add("                                 ");
                lstReport.Items.Add("حقوق خالص = " + "حقوق - کسورات");
                lstReport.Items.Add("حقوق خالص" + " :              "  + (salary - (salaryTax + payeTax + takmiliTax)));
                lstReport.Items.Add("                                 ");
                //lstReport.Items.Add("                                 ");
                lstReport.Items.Add("               : امضا مدیر مالی  ");

            }


        }

        private void frmSalary_Load(object sender, EventArgs e)    ///////////////// فــــرم لـــود  ///////////////////
        {
            txtName.Focus();
            txtName.Clear();
            txtFamily.Text = "";
            txtCodeMeli.Clear();
            radMale.Checked = true;
            radSingle.Checked = true;
            cboChild.SelectedIndex = 0;
            cboBimePaye.SelectedIndex = 0;
            txtSalary.Text = "";
            txtSalaryTax.Text = "";
            txtPayeTax.Text = "";
            txtTakmiliTax.Text = "";
            lstReport.Items.Clear();
            chkTakmili.Checked = false;
            toolTip1.SetToolTip(txtCodeMeli,"کد ملی یازده رقم عدد 9 میباشد");
            toolTip1.SetToolTip(cboBimePaye, "خدمات درمانی پیش فرض می باشد");
            btnClear.Enabled = false; 
        }

        
        private void txtSalary_TextChanged(object sender, EventArgs e)
        {
            btnCompute.Enabled = true;
            btnClear.Enabled = true;
           
        }

        
        
    }
}


