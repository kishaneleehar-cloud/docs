from openpyxl import Workbook

class PayrollDashboard:
    def __init__(self, filename):
        self.filename = filename
        self.workbook = Workbook()
        self.sheet = self.workbook.active
        self.sheet.title = "Payroll Analytics"

    def create_headers(self):
        headers = ["Employee ID", "Employee Name", "Base Salary", "Bonuses", "Deductions", "Net Pay"]
        self.sheet.append(headers)

    def add_payroll_data(self, data):
        for row in data:
            self.sheet.append(row)

    def save(self):
        self.workbook.save(self.filename)
        print(f"Dashboard saved as {self.filename}")

# Example usage:
if __name__ == '__main__':
    filename = 'payroll_dashboard.xlsx'
    dashboard = PayrollDashboard(filename)
    dashboard.create_headers()
    # Example payroll data
    payroll_data = [
        [1, 'Alice Smith', 60000, 5000, 2000, 63000],
        [2, 'Bob Johnson', 55000, 3000, 1500, 56500],
    ]
    dashboard.add_payroll_data(payroll_data)
    dashboard.save()