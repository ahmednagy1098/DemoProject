using System.Data;
using System.Linq;

namespace DemoProject
{
    // عمود "رقم المعامله بالرخصه" في صفحة الاستثمارات
    // الربط: investments.land_fk = lands.land_id = projects.land_fk
    public partial class InvestmentsControl
    {
        // بيضيف العمود على جدول الاستثمارات قبل ما يتعرض في الجريد
        private void AddLicenseNumberColumn(DataTable table)
        {
            // جداول المستندات والملاحظات مفيهاش investments_id
            if (!table.Columns.Contains("investments_id")) return;

            // رقم القطعة => أرقام المعاملة لكل المشاريع اللي عليها
            var licenseByLand = projectsTableAdapter.GetData()
                .Where(p => !p.Island_fkNull() && p.land_fk != "0"
                         && !p.IsLicense_NumberNull()
                         && !string.IsNullOrWhiteSpace(p.License_Number)
                         && p.License_Number.Trim().ToLower() != "x")
                .GroupBy(p => p.land_fk)
                .ToDictionary(g => g.Key,
                              g => string.Join(" , ", g.Select(p => p.License_Number.Trim()).Distinct()));

            // رقم الاستثمار => رقم القطعة من الداتابيز
            // (الجريد بيعرض land_fk فاضي لو بيبدأ بـ % أو *)
            var landByInvestment = investmentsTableAdapter.GetData()
                .Where(i => !i.Island_fkNull())
                .GroupBy(i => i.investments_id)
                .ToDictionary(g => g.Key, g => g.First().land_fk);

            DataColumn column = table.Columns.Add("License_Number", typeof(string));

            foreach (DataRow row in table.Rows)
            {
                string numbers = null;

                if (landByInvestment.TryGetValue(row["investments_id"].ToString(), out var landId))
                    licenseByLand.TryGetValue(landId, out numbers);

                row[column] = numbers ?? "";
            }

            column.ReadOnly = true; // التعديل من صفحة المشاريع
        }

        // اسم العمود ومكانه في الجريد
        private void SetupLicenseNumberColumn()
        {
            var column = advancedDataGridView1.Columns["License_Number"];
            if (column == null) return;

            column.HeaderText = "رقم المعامله بالرخصه";
            column.ReadOnly = true;
            column.DisplayIndex = advancedDataGridView1.Columns["Name_Projects"].DisplayIndex + 1;
        }
    }
}
