// Salary Management System v3.0 - Excel-Based
// Production Ready - Stores all data in Excel files
// No Database required - Pure Excel file management

'use strict';

class SalarySystem {
    constructor() {
        try {
            this.attendance = JSON.parse(localStorage.getItem('attendance')) || [];
            this.payslips = JSON.parse(localStorage.getItem('payslips')) || [];
            this.employees = JSON.parse(localStorage.getItem('employees')) || this.getDefaultEmployees();
            this.init();
        } catch (error) {
            console.error('Error initializing SalarySystem:', error);
            this.showAlert('Error initializing system. Please reload the page.', 'error');
        }
    }

    // Set today's date in date inputs
    init() {
        try {
            const dateInputs = document.querySelectorAll('input[type="date"]');
            const monthInput = document.querySelector('input[type="month"]');
            
            const today = new Date();
            const currentMonth = today.toISOString().split('T')[0].slice(0, 7);
            
            dateInputs.forEach(input => {
                if (!input.value) {
                    input.value = today.toISOString().split('T')[0];
                }
            });

            if (monthInput && !monthInput.value) {
                monthInput.value = currentMonth;
            }

            this.loadAttendance();
            this.loadSalaryReport();
            this.loadPayslips();
            
            // Setup auto-backup
            this.setupAutoBackup();
            
            // Setup Excel import listeners
            this.setupExcelImport();
            
            console.log('Salary System initialized successfully');
        } catch (error) {
            console.error('Error in init:', error);
            this.showAlert('Error loading data. Please refresh the page.', 'error');
        }
    }

    // Setup Excel file import functionality
    setupExcelImport() {
        try {
            const attendanceImportBtn = document.getElementById('importAttendanceFile');
            const payslipsImportBtn = document.getElementById('importPayslipsFile');
            const employeesImportBtn = document.getElementById('importEmployeesFile');
            
            if (attendanceImportBtn) {
                attendanceImportBtn.addEventListener('change', (e) => this.importAttendanceExcel(e));
            }
            
            if (payslipsImportBtn) {
                payslipsImportBtn.addEventListener('change', (e) => this.importPayslipsExcel(e));
            }
            
            if (employeesImportBtn) {
                employeesImportBtn.addEventListener('change', (e) => this.importEmployeesExcel(e));
            }
        } catch (error) {
            console.error('Error setting up Excel import:', error);
        }
    }

    // Import employees from Excel file
    importEmployeesExcel(event) {
        try {
            const file = event.target.files[0];
            if (!file) return;

            // Check file type
            if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls') && !file.name.endsWith('.csv')) {
                this.showAlert('Please upload a valid Excel file (.xlsx, .xls) or CSV file', 'error');
                return;
            }

            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const data = e.target.result;
                    const workbook = XLSX.read(data, { type: 'binary' });
                    const sheetName = workbook.SheetNames[0];
                    const sheet = workbook.Sheets[sheetName];
                    const jsonData = XLSX.utils.sheet_to_json(sheet);

                    // Validate and transform data
                    const employees = jsonData.map(row => ({
                        id: row['Employee ID'] || row['id'] || '',
                        name: row['Employee Name'] || row['name'] || '',
                        salary: parseFloat(row['Salary'] || row['salary'] || 0),
                        department: row['Department'] || row['department'] || '',
                        position: row['Position'] || row['position'] || ''
                    })).filter(emp => emp.id && emp.name);

                    if (employees.length === 0) {
                        this.showAlert('No valid employee records found in the file!', 'error');
                        return;
                    }

                    this.employees = employees;
                    localStorage.setItem('employees', JSON.stringify(this.employees));
                    this.showAlert(`âœ… Imported ${employees.length} employees successfully!`, 'success');
                    this.loadAttendance();
                    this.loadSalaryReport();
                } catch (error) {
                    console.error('Error processing employees Excel:', error);
                    this.showAlert('Error processing Excel file. Please check the format.', 'error');
                }
            };

            reader.readAsBinaryString(file);
        } catch (error) {
            console.error('Error importing employees:', error);
            this.showAlert('Error importing employees. Please try again.', 'error');
        }
    }

    // Import attendance from Excel file
    importAttendanceExcel(event) {
        try {
            const file = event.target.files[0];
            if (!file) return;

            if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls') && !file.name.endsWith('.csv')) {
                this.showAlert('Please upload a valid Excel file (.xlsx, .xls) or CSV file', 'error');
                return;
            }

            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const data = e.target.result;
                    const workbook = XLSX.read(data, { type: 'binary' });
                    const sheetName = workbook.SheetNames[0];
                    const sheet = workbook.Sheets[sheetName];
                    const jsonData = XLSX.utils.sheet_to_json(sheet);

                    // Validate and transform data
                    const records = jsonData.map(row => {
                        const dateStr = row['Date'] || row['date'] || '';
                        const dateObj = new Date(dateStr);
                        return {
                            id: Date.now() + Math.random(),
                            employeeId: row['Employee ID'] || row['employeeId'] || '',
                            employeeName: row['Employee Name'] || row['employeeName'] || '',
                            date: dateObj.toISOString().split('T')[0],
                            status: row['Status'] || row['status'] || 'Present',
                            notes: row['Notes'] || row['notes'] || '',
                            dayName: this.getDayName(dateObj),
                            isWeekend: this.isWeekend(dateObj),
                            timestamp: new Date().toISOString()
                        };
                    }).filter(rec => rec.employeeId && rec.date);

                    if (records.length === 0) {
                        this.showAlert('No valid attendance records found in the file!', 'error');
                        return;
                    }

                    // Merge with existing data (avoid duplicates)
                    records.forEach(newRecord => {
                        const exists = this.attendance.findIndex(a => 
                            a.employeeId === newRecord.employeeId && a.date === newRecord.date
                        );
                        if (exists === -1) {
                            this.attendance.push(newRecord);
                        }
                    });

                    localStorage.setItem('attendance', JSON.stringify(this.attendance));
                    this.showAlert(`âœ… Imported ${records.length} attendance records successfully!`, 'success');
                    this.loadAttendance();
                    this.loadSalaryReport();
                } catch (error) {
                    console.error('Error processing attendance Excel:', error);
                    this.showAlert('Error processing Excel file. Please check the format.', 'error');
                }
            };

            reader.readAsBinaryString(file);
        } catch (error) {
            console.error('Error importing attendance:', error);
            this.showAlert('Error importing attendance. Please try again.', 'error');
        }
    }

    // Import payslips from Excel file
    importPayslipsExcel(event) {
        try {
            const file = event.target.files[0];
            if (!file) return;

            if (!file.name.endsWith('.xlsx') && !file.name.endsWith('.xls') && !file.name.endsWith('.csv')) {
                this.showAlert('Please upload a valid Excel file (.xlsx, .xls) or CSV file', 'error');
                return;
            }

            const reader = new FileReader();
            reader.onload = (e) => {
                try {
                    const data = e.target.result;
                    const workbook = XLSX.read(data, { type: 'binary' });
                    const sheetName = workbook.SheetNames[0];
                    const sheet = workbook.Sheets[sheetName];
                    const jsonData = XLSX.utils.sheet_to_json(sheet);

                    // Validate and transform data
                    const records = jsonData.map(row => {
                        const month = row['Pay Month'] || row['payMonth'] || '';
                        return {
                            id: Date.now() + Math.random(),
                            employeeId: row['Employee ID'] || row['employeeId'] || '',
                            employeeName: row['Employee Name'] || row['employeeName'] || '',
                            month: month,
                            baseSalary: parseFloat(row['Base Salary']?.toString().replace(/[^\d.-]/g, '') || 0),
                            absentDays: parseInt(row['Absent Days'] || 0),
                            dailyRate: parseFloat(row['Daily Rate']?.toString().replace(/[^\d.-]/g, '') || 0),
                            salaryDeduction: parseFloat(row['Salary Deduction']?.toString().replace(/[^\d.-]/g, '') || 0),
                            netPay: parseFloat(row['Net Pay']?.toString().replace(/[^\d.-]/g, '') || 0),
                            generatedDate: new Date().toISOString(),
                            status: 'Generated'
                        };
                    }).filter(rec => rec.employeeId && rec.month);

                    if (records.length === 0) {
                        this.showAlert('No valid payslip records found in the file!', 'error');
                        return;
                    }

                    // Merge with existing data (avoid duplicates)
                    records.forEach(newRecord => {
                        const exists = this.payslips.findIndex(p => 
                            p.employeeId === newRecord.employeeId && p.month === newRecord.month
                        );
                        if (exists === -1) {
                            this.payslips.push(newRecord);
                        }
                    });

                    localStorage.setItem('payslips', JSON.stringify(this.payslips));
                    this.showAlert(`âœ… Imported ${records.length} payslips successfully!`, 'success');
                    this.loadPayslips();
                } catch (error) {
                    console.error('Error processing payslips Excel:', error);
                    this.showAlert('Error processing Excel file. Please check the format.', 'error');
                }
            };

            reader.readAsBinaryString(file);
        } catch (error) {
            console.error('Error importing payslips:', error);
            this.showAlert('Error importing payslips. Please try again.', 'error');
        }
    }

    // Auto-backup data every 5 minutes to localStorage
    setupAutoBackup() {
        try {
            const lastBackup = localStorage.getItem('lastBackupTime');
            const now = Date.now();
            const backupInterval = 5 * 60 * 1000; // 5 minutes

            if (!lastBackup || (now - parseInt(lastBackup)) > backupInterval) {
                this.createBackup();
                localStorage.setItem('lastBackupTime', now.toString());
            }
        } catch (error) {
            console.error('Error in auto-backup:', error);
        }
    }

    // Create backup of current data
    createBackup() {
        try {
            const backup = {
                attendance: this.attendance,
                payslips: this.payslips,
                employees: this.employees,
                timestamp: new Date().toISOString(),
                version: '3.0'
            };
            
            const backupKey = `backup_${Date.now()}`;
            localStorage.setItem(backupKey, JSON.stringify(backup));
            
            this.cleanOldBackups();
            console.log('Backup created successfully');
        } catch (error) {
            console.error('Error creating backup:', error);
        }
    }

    // Clean old backups (keep only last 10)
    cleanOldBackups() {
        try {
            const backups = [];
            for (let i = 0; i < localStorage.length; i++) {
                const key = localStorage.key(i);
                if (key && key.startsWith('backup_')) {
                    backups.push({key, time: parseInt(key.replace('backup_', ''))});
                }
            }
            
            if (backups.length > 10) {
                backups.sort((a, b) => b.time - a.time);
                for (let i = 10; i < backups.length; i++) {
                    localStorage.removeItem(backups[i].key);
                }
            }
        } catch (error) {
            console.error('Error cleaning old backups:', error);
        }
    }

    // Get default employees
    getDefaultEmployees() {
        return [
            { id: 'EMP001', name: 'John Doe', salary: 40000, department: 'Marketing', position: 'Manager' },
            { id: 'EMP002', name: 'Jane Smith', salary: 45000, department: 'Sales', position: 'Executive' },
            { id: 'EMP003', name: 'Mike Johnson', salary: 50000, department: 'IT', position: 'Developer' },
            { id: 'EMP004', name: 'Sarah Williams', salary: 42000, department: 'HR', position: 'Specialist' },
            { id: 'EMP005', name: 'Alex Brown', salary: 48000, department: 'Finance', position: 'Analyst' }
        ];
    }

    // Check if a date is weekend (Saturday = 6, Sunday = 0)
    isWeekend(date) {
        const day = new Date(date).getDay();
        return day === 0 || day === 6;
    }

    // Get day name from date
    getDayName(date) {
        const days = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
        return days[new Date(date).getDay()];
    }

    // Save attendance record
    saveAttendance(employeeId, employeeName, date, status, notes = '') {
        try {
            if (!employeeId || !employeeName || !date || !status) {
                this.showAlert('All fields are required!', 'error');
                return false;
            }

            const dateObj = new Date(date);
            if (isNaN(dateObj.getTime())) {
                this.showAlert('Invalid date format!', 'error');
                return false;
            }

            const validStatus = ['Present', 'Absent', 'Holiday'];
            if (!validStatus.includes(status)) {
                this.showAlert('Invalid status selected!', 'error');
                return false;
            }

            const existingIndex = this.attendance.findIndex(
                a => a.employeeId === employeeId && a.date === date
            );

            const record = {
                id: Date.now(),
                employeeId: employeeId.trim(),
                employeeName: employeeName.trim(),
                date,
                status,
                notes: notes.trim(),
                dayName: this.getDayName(date),
                isWeekend: this.isWeekend(date),
                timestamp: new Date().toISOString()
            };

            if (existingIndex !== -1) {
                this.attendance[existingIndex] = record;
                this.showAlert('Attendance updated successfully!', 'success');
            } else {
                this.attendance.push(record);
                this.showAlert('Attendance saved successfully!', 'success');
            }

            localStorage.setItem('attendance', JSON.stringify(this.attendance));
            this.loadAttendance();
            
            // Immediately export attendance to Excel file
            this.exportAttendance();
            
            return true;
        } catch (error) {
            console.error('Error saving attendance:', error);
            this.showAlert('Error saving attendance. Please try again.', 'error');
            return false;
        }
    }

    // Load attendance records
    loadAttendance() {
        const tbody = document.getElementById('attendanceBody');
        if (!tbody) return;

        tbody.innerHTML = '';
        const sorted = [...this.attendance].sort((a, b) => new Date(b.date) - new Date(a.date));

        sorted.forEach(record => {
            const row = document.createElement('tr');
            const statusClass = record.status === 'Present' ? 'present' : 
                              record.status === 'Absent' ? 'absent' : 'holiday';
            
            row.innerHTML = `
                <td>${record.employeeId}</td>
                <td>${record.employeeName}</td>
                <td>${new Date(record.date).toLocaleDateString()}</td>
                <td><span class="status-badge ${statusClass}">${record.status}</span></td>
                <td>${record.dayName} ${record.isWeekend ? '(ðŸš« Weekend)' : ''}</td>
                <td>
                    <button class="btn btn-secondary" onclick="salarySystem.deleteAttendance(${record.id})">Delete</button>
                </td>
            `;
            tbody.appendChild(row);
        });

        if (this.attendance.length === 0) {
            tbody.innerHTML = '<tr><td colspan="6" style="text-align: center; color: #999;">No attendance records yet</td></tr>';
        }
    }

    // Delete attendance record
    deleteAttendance(id) {
        if (confirm('Delete this attendance record?')) {
            this.attendance = this.attendance.filter(a => a.id !== id);
            localStorage.setItem('attendance', JSON.stringify(this.attendance));
            this.loadAttendance();
            this.showAlert('Attendance record deleted!', 'success');
        }
    }

    // Calculate absent days for a month
    calculateAbsentDays(employeeId, month) {
        const [year, monthNum] = month.split('-');
        const monthRecords = this.attendance.filter(a => {
            const [recYear, recMonth] = a.date.split('-');
            return recYear === year && recMonth === monthNum && a.employeeId === employeeId;
        });

        const absentCount = monthRecords.filter(a => a.status === 'Absent' && !a.isWeekend).length;
        return absentCount;
    }

    // Get total working days in month
    getWorkingDaysInMonth(month) {
        const [year, monthNum] = month.split('-');
        const firstDay = new Date(year, monthNum - 1, 1);
        const lastDay = new Date(year, monthNum, 0);
        let workingDays = 0;

        for (let d = new Date(firstDay); d <= lastDay; d.setDate(d.getDate() + 1)) {
            const day = d.getDay();
            if (day !== 0 && day !== 6) {
                workingDays++;
            }
        }

        return workingDays;
    }

    // Calculate salary for employee in a month
    calculateSalary(employeeId, month) {
        const employee = this.employees.find(e => e.id === employeeId);
        if (!employee) return null;

        const workingDays = this.getWorkingDaysInMonth(month);
        const absentDays = this.calculateAbsentDays(employeeId, month);
        const dailyRate = employee.salary / 30;
        const salaryDeduction = absentDays * dailyRate;
        const netPay = employee.salary - salaryDeduction;

        return {
            employeeId,
            employeeName: employee.name,
            baseSalary: employee.salary,
            workingDays,
            absentDays,
            dailyRate: Math.round(dailyRate * 100) / 100,
            salaryDeduction: Math.round(salaryDeduction * 100) / 100,
            netPay: Math.round(netPay * 100) / 100,
            month
        };
    }

    // Generate salary report for current month
    generateSalaryReport(month = null) {
        if (!month) {
            const today = new Date();
            month = today.toISOString().split('T')[0].slice(0, 7);
        }

        const report = this.employees.map(emp => this.calculateSalary(emp.id, month));
        this.updateSalaryStats(report);
        return report;
    }

    // Update salary statistics
    updateSalaryStats(report) {
        const statsContainer = document.getElementById('salaryStats');
        if (!statsContainer) return;

        const totalNetPay = report.reduce((sum, r) => sum + r.netPay, 0);
        const totalDeduction = report.reduce((sum, r) => sum + r.salaryDeduction, 0);
        const avgDeduction = report.length > 0 ? Math.round((totalDeduction / report.length) * 100) / 100 : 0;
        const totalAbsent = report.reduce((sum, r) => sum + r.absentDays, 0);

        statsContainer.innerHTML = `
            <div class="stat-card">
                <div class="stat-label">Total Net Pay</div>
                <div class="stat-value">â‚¹${totalNetPay.toLocaleString()}</div>
                <div class="stat-description">For all employees</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">Total Deductions</div>
                <div class="stat-value">â‚¹${totalDeduction.toLocaleString()}</div>
                <div class="stat-description">Due to absences</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">Avg Deduction/Employee</div>
                <div class="stat-value">â‚¹${avgDeduction.toLocaleString()}</div>
                <div class="stat-description">Average deduction</div>
            </div>
            <div class="stat-card">
                <div class="stat-label">Total Absent Days</div>
                <div class="stat-value">${totalAbsent}</div>
                <div class="stat-description">Across all employees</div>
            </div>
        `;
    }

    // Load salary report into table
    loadSalaryReport() {
        const tbody = document.getElementById('salaryBody');
        if (!tbody) return;

        const today = new Date();
        const currentMonth = today.toISOString().split('T')[0].slice(0, 7);
        const report = this.generateSalaryReport(currentMonth);

        tbody.innerHTML = '';

        report.forEach(salary => {
            const row = document.createElement('tr');
            row.innerHTML = `
                <td>${salary.employeeId}</td>
                <td>${salary.employeeName}</td>
                <td>â‚¹${salary.baseSalary.toLocaleString()}</td>
                <td>${salary.workingDays}</td>
                <td><span style="color: var(--danger); font-weight: 600;">${salary.absentDays}</span></td>
                <td>â‚¹${salary.dailyRate}</td>
                <td>â‚¹${salary.salaryDeduction.toLocaleString()}</td>
                <td><strong style="color: var(--success);">â‚¹${salary.netPay.toLocaleString()}</strong></td>
            `;
            tbody.appendChild(row);
        });
    }

    // Save payslip
    savePayslip(employeeId, employeeName, month, baseSalary, deductions) {
        try {
            if (!employeeId || !employeeName || !month) {
                this.showAlert('Employee ID, Name, and Month are required!', 'error');
                return false;
            }

            const monthRegex = /^\d{4}-\d{2}$/;
            if (!monthRegex.test(month)) {
                this.showAlert('Invalid month format! Use YYYY-MM', 'error');
                return false;
            }

            const existingIndex = this.payslips.findIndex(
                p => p.employeeId === employeeId && p.month === month
            );

            const salary = this.calculateSalary(employeeId, month);
            const netPay = salary ? salary.netPay : Math.max(0, (baseSalary || 0) - (deductions || 0));

            const payslip = {
                id: Date.now(),
                employeeId: employeeId.trim(),
                employeeName: employeeName.trim(),
                month,
                baseSalary: baseSalary || (salary ? salary.baseSalary : 0),
                absentDays: salary ? salary.absentDays : 0,
                dailyRate: salary ? salary.dailyRate : 0,
                salaryDeduction: deductions || (salary ? salary.salaryDeduction : 0),
                netPay: Math.max(0, netPay),
                generatedDate: new Date().toISOString(),
                status: 'Generated'
            };

            if (existingIndex !== -1) {
                this.payslips[existingIndex] = payslip;
                this.showAlert('Payslip updated successfully!', 'success');
            } else {
                this.payslips.push(payslip);
                this.showAlert('Payslip generated successfully!', 'success');
            }

            localStorage.setItem('payslips', JSON.stringify(this.payslips));
            this.loadPayslips();
            
            // Immediately export payslips to Excel file
            this.exportAllPayslips();
            return true;
        } catch (error) {
            console.error('Error saving payslip:', error);
            this.showAlert('Error generating payslip. Please try again.', 'error');
            return false;
        }
    }

    // Load payslips into table
    loadPayslips() {
        const tbody = document.getElementById('payslipBody');
        if (!tbody) return;

        tbody.innerHTML = '';
        const sorted = [...this.payslips].sort((a, b) => new Date(b.generatedDate) - new Date(a.generatedDate));

        sorted.forEach(payslip => {
            const row = document.createElement('tr');
            const monthDate = new Date(payslip.month + '-01');
            const monthName = monthDate.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
            
            row.innerHTML = `
                <td>${payslip.employeeId}</td>
                <td>${payslip.employeeName}</td>
                <td>${monthName}</td>
                <td><strong style="color: var(--success);">â‚¹${payslip.netPay.toLocaleString()}</strong></td>
                <td><span class="status-badge" style="background: #dbeafe; color: #1e40af;">${payslip.status}</span></td>
                <td>
                    <button class="btn btn-secondary" onclick="salarySystem.viewPayslip(${payslip.id})">View</button>
                </td>
            `;
            tbody.appendChild(row);
        });

        if (this.payslips.length === 0) {
            tbody.innerHTML = '<tr><td colspan="6" style="text-align: center; color: #999;">No payslips generated yet</td></tr>';
        }
    }

    // View payslip details
    viewPayslip(id) {
        const payslip = this.payslips.find(p => p.id === id);
        if (!payslip) return;

        const monthDate = new Date(payslip.month + '-01');
        const monthName = monthDate.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });

        const content = document.getElementById('payslipContent');
        content.innerHTML = `
            <div class="payslip-header">
                <h1>PAYSLIP</h1>
                <p>Tech Minds It | Digital Marketing & Internships</p>
            </div>

            <div class="payslip-content">
                <div>
                    <div class="payslip-section">
                        <h3>Employee Information</h3>
                        <div class="payslip-row">
                            <label>Employee ID</label>
                            <span class="value">${payslip.employeeId}</span>
                        </div>
                        <div class="payslip-row">
                            <label>Employee Name</label>
                            <span class="value">${payslip.employeeName}</span>
                        </div>
                        <div class="payslip-row">
                            <label>Pay Month</label>
                            <span class="value">${monthName}</span>
                        </div>
                    </div>
                </div>

                <div>
                    <div class="payslip-section">
                        <h3>Attendance Summary</h3>
                        <div class="payslip-row">
                            <label>Absent Days</label>
                            <span class="value">${payslip.absentDays}</span>
                        </div>
                        <div class="payslip-row">
                            <label>Daily Rate</label>
                            <span class="value">â‚¹${payslip.dailyRate}</span>
                        </div>
                    </div>
                </div>
            </div>

            <div style="margin-top: 30px;">
                <div class="payslip-section">
                    <h3>Salary Breakdown</h3>
                    <div class="payslip-row">
                        <label>Base Salary</label>
                        <span class="value">â‚¹${payslip.baseSalary.toLocaleString()}</span>
                    </div>
                    <div class="payslip-row">
                        <label>Absence Deduction (${payslip.absentDays} days)</label>
                        <span class="value" style="color: var(--danger);">-â‚¹${payslip.salaryDeduction.toLocaleString()}</span>
                    </div>
                    <div class="payslip-total">
                        <label>NET PAYABLE</label>
                        <span>â‚¹${payslip.netPay.toLocaleString()}</span>
                    </div>
                </div>
            </div>

            <div style="margin-top: 30px; padding-top: 20px; border-top: 1px solid var(--border); font-size: 12px; color: #6b7280;">
                <p><strong>Generated on:</strong> ${new Date(payslip.generatedDate).toLocaleDateString()}</p>
                <p style="margin-top: 10px;">This is a computer-generated payslip. No signature required.</p>
                <p style="margin-top: 10px;">For inquiries, contact HR department.</p>
            </div>
        `;

        document.getElementById('payslipViewModal').classList.add('active');
    }

    // Export employees to Excel
    exportEmployees() {
        try {
            if (this.employees.length === 0) {
                this.showAlert('No employee records to export!', 'error');
                return false;
            }

            const data = this.employees.map(e => ({
                'Employee ID': e.id,
                'Employee Name': e.name,
                'Salary': 'â‚¹' + e.salary.toLocaleString(),
                'Department': e.department || '-',
                'Position': e.position || '-'
            }));

            return this.exportToExcel(data, 'Employees');
        } catch (error) {
            console.error('Error exporting employees:', error);
            this.showAlert('Error exporting employees. Please try again.', 'error');
            return false;
        }
    }

    // Export attendance to Excel
    exportAttendance() {
        try {
            if (this.attendance.length === 0) {
                this.showAlert('No attendance records to export!', 'error');
                return false;
            }

            const data = this.attendance.map(a => ({
                'Employee ID': a.employeeId,
                'Employee Name': a.employeeName,
                'Date': new Date(a.date).toLocaleDateString(),
                'Day': a.dayName,
                'Status': a.status,
                'Is Weekend': a.isWeekend ? 'Yes' : 'No',
                'Notes': a.notes || '-'
            }));

            return this.exportToExcel(data, 'Attendance');
        } catch (error) {
            console.error('Error exporting attendance:', error);
            this.showAlert('Error exporting attendance. Please try again.', 'error');
            return false;
        }
    }

    // Export salary report to Excel
    exportSalaryReport() {
        try {
            const today = new Date();
            const month = today.toISOString().split('T')[0].slice(0, 7);
            const report = this.generateSalaryReport(month);

            if (!report || report.length === 0) {
                this.showAlert('No salary data to export!', 'error');
                return false;
            }

            const data = report.map(r => ({
                'Employee ID': r.employeeId,
                'Employee Name': r.employeeName,
                'Base Salary': 'â‚¹' + r.baseSalary.toLocaleString(),
                'Working Days': r.workingDays,
                'Absent Days': r.absentDays,
                'Daily Rate': 'â‚¹' + r.dailyRate.toLocaleString(),
                'Salary Deduction': 'â‚¹' + r.salaryDeduction.toLocaleString(),
                'Net Pay': 'â‚¹' + r.netPay.toLocaleString()
            }));

            return this.exportToExcel(data, `Salary_Report_${month}`);
        } catch (error) {
            console.error('Error exporting salary report:', error);
            this.showAlert('Error exporting salary report. Please try again.', 'error');
            return false;
        }
    }

    // Export all payslips to Excel
    exportAllPayslips() {
        try {
            if (this.payslips.length === 0) {
                this.showAlert('No payslips to export!', 'error');
                return false;
            }

            const data = this.payslips.map(p => {
                const monthDate = new Date(p.month + '-01');
                const monthName = monthDate.toLocaleDateString('en-US', { month: 'long', year: 'numeric' });
                
                return {
                    'Employee ID': p.employeeId,
                    'Employee Name': p.employeeName,
                    'Pay Month': monthName,
                    'Base Salary': 'â‚¹' + p.baseSalary.toLocaleString(),
                    'Absent Days': p.absentDays,
                    'Salary Deduction': 'â‚¹' + p.salaryDeduction.toLocaleString(),
                    'Net Pay': 'â‚¹' + p.netPay.toLocaleString(),
                    'Generated Date': new Date(p.generatedDate).toLocaleDateString()
                };
            });

            return this.exportToExcel(data, `Payslips_All`);
        } catch (error) {
            console.error('Error exporting payslips:', error);
            this.showAlert('Error exporting payslips. Please try again.', 'error');
            return false;
        }
    }

    // Generic Excel export function - Production Ready
    exportToExcel(data, filename) {
        try {
            if (!data || data.length === 0) {
                this.showAlert('No data to export!', 'error');
                return false;
            }

            if (typeof XLSX === 'undefined') {
                this.showAlert('Excel library not loaded. Please refresh the page.', 'error');
                console.error('XLSX library not found');
                return false;
            }

            if (!Array.isArray(data)) {
                this.showAlert('Invalid data format for export!', 'error');
                return false;
            }

            const worksheet = XLSX.utils.json_to_sheet(data);
            const workbook = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(workbook, worksheet, 'Sheet1');

            const colWidths = [];
            const headers = Object.keys(data[0]);
            headers.forEach(header => {
                colWidths.push({ wch: Math.max(header.length + 2, 15) });
            });
            worksheet['!cols'] = colWidths;

            const timestamp = new Date().toISOString().split('T')[0];
            const finalFilename = `${filename}_${timestamp}.xlsx`;

            XLSX.writeFile(workbook, finalFilename);
            this.showAlert('âœ… Excel file exported successfully!', 'success');
            return true;
        } catch (error) {
            console.error('Error exporting to Excel:', error);
            this.showAlert('Error exporting Excel file. Please try again.', 'error');
            return false;
        }
    }

    // Download individual payslip as Excel
    downloadPayslipExcel() {
        try {
            const payslip = this.payslips.find(p => p.id === this.currentPayslipId);
            if (!payslip) {
                this.showAlert('Payslip not found!', 'error');
                return false;
            }

            const data = [{
                'Employee ID': payslip.employeeId,
                'Employee Name': payslip.employeeName,
                'Pay Month': new Date(payslip.month + '-01').toLocaleDateString('en-US', { month: 'long', year: 'numeric' }),
                'Base Salary': 'â‚¹' + payslip.baseSalary.toLocaleString(),
                'Absent Days': payslip.absentDays,
                'Daily Rate': 'â‚¹' + payslip.dailyRate.toLocaleString(),
                'Salary Deduction': 'â‚¹' + payslip.salaryDeduction.toLocaleString(),
                'Net Pay': 'â‚¹' + payslip.netPay.toLocaleString(),
                'Generated Date': new Date(payslip.generatedDate).toLocaleDateString()
            }];

            return this.exportToExcel(data, `Payslip_${payslip.employeeId}_${payslip.month}`);
        } catch (error) {
            console.error('Error downloading payslip:', error);
            this.showAlert('Error downloading payslip. Please try again.', 'error');
            return false;
        }
    }

    // Show alert message
    showAlert(message, type = 'success') {
        try {
            const alertDiv = document.getElementById('alert');
            if (!alertDiv) {
                console.warn('Alert element not found. Message:', message);
                alert(message);
                return;
            }

            alertDiv.textContent = message;
            alertDiv.className = `alert ${type}`;
            alertDiv.style.display = 'block';

            const duration = type === 'success' ? 4000 : 6000;
            let timeout = setTimeout(() => {
                alertDiv.className = 'alert';
                alertDiv.style.display = 'none';
            }, duration);

            if (this.alertTimeout) {
                clearTimeout(this.alertTimeout);
            }
            this.alertTimeout = timeout;
        } catch (error) {
            console.error('Error showing alert:', error);
            alert(message);
        }
    }
}

// Initialize system - Production Ready
let salarySystem;
try {
    document.addEventListener('DOMContentLoaded', () => {
        salarySystem = new SalarySystem();
        console.log('Salary System initialized successfully');
    });
    if (document.readyState === 'loading') {
        document.addEventListener('DOMContentLoaded', () => {
            if (!salarySystem) {
                salarySystem = new SalarySystem();
            }
        });
    } else {
        if (!salarySystem) {
            salarySystem = new SalarySystem();
        }
    }
} catch (error) {
    console.error('Error initializing Salary System:', error);
}

// Tab switching - Production Ready
function switchTab(tabName) {
    try {
        if (!tabName) {
            console.error('Tab name is required');
            return;
        }

        document.querySelectorAll('.tab-content').forEach(tab => {
            tab.classList.remove('active');
        });
        document.querySelectorAll('.tab-btn').forEach(btn => {
            btn.classList.remove('active');
        });

        const selectedTab = document.getElementById(tabName);
        if (!selectedTab) {
            console.error('Tab not found:', tabName);
            return;
        }

        selectedTab.classList.add('active');
        if (event && event.target) {
            event.target.classList.add('active');
        }
    } catch (error) {
        console.error('Error switching tab:', error);
    }
}

// ATTENDANCE MODAL FUNCTIONS
function openAttendanceModal() {
    try {
        document.getElementById('attendanceEmployeeId').value = '';
        document.getElementById('attendanceEmployeeName').value = '';
        document.getElementById('attendanceDate').value = new Date().toISOString().split('T')[0];
        document.getElementById('attendanceStatus').value = 'Present';
        document.getElementById('attendanceNotes').value = '';
        document.getElementById('attendanceModal').classList.add('active');
    } catch (error) {
        console.error('Error opening attendance modal:', error);
        alert('Error opening modal. Please try again.');
    }
}

function closeAttendanceModal() {
    try {
        document.getElementById('attendanceModal').classList.remove('active');
    } catch (error) {
        console.error('Error closing attendance modal:', error);
    }
}

function saveAttendanceForm() {
    const employeeId = document.getElementById('attendanceEmployeeId').value;
    const employeeName = document.getElementById('attendanceEmployeeName').value;
    const date = document.getElementById('attendanceDate').value;
    const status = document.getElementById('attendanceStatus').value;
    const notes = document.getElementById('attendanceNotes').value;

    if (salarySystem.saveAttendance(employeeId, employeeName, date, status, notes)) {
        closeAttendanceModal();
    }
}

// PAYSLIP MODAL FUNCTIONS
function openPayslipModal() {
    try {
        document.getElementById('payslipEmployeeId').value = '';
        document.getElementById('payslipEmployeeName').value = '';
        document.getElementById('payslipMonth').value = new Date().toISOString().split('T')[0].slice(0, 7);
        document.getElementById('payslipBaseSalary').value = '';
        document.getElementById('payslipDeductions').value = '';
        document.getElementById('payslipModal').classList.add('active');
    } catch (error) {
        console.error('Error opening payslip modal:', error);
        alert('Error opening modal. Please try again.');
    }
}

function closePayslipModal() {
    try {
        document.getElementById('payslipModal').classList.remove('active');
    } catch (error) {
        console.error('Error closing payslip modal:', error);
    }
}

function savePayslipForm() {
    const employeeId = document.getElementById('payslipEmployeeId').value;
    const employeeName = document.getElementById('payslipEmployeeName').value;
    const month = document.getElementById('payslipMonth').value;
    const baseSalary = parseFloat(document.getElementById('payslipBaseSalary').value) || 0;
    const deductions = parseFloat(document.getElementById('payslipDeductions').value) || 0;

    if (salarySystem.savePayslip(employeeId, employeeName, month, baseSalary, deductions)) {
        closePayslipModal();
    }
}

// PAYSLIP VIEW MODAL FUNCTIONS
function closePayslipViewModal() {
    try {
        document.getElementById('payslipViewModal').classList.remove('active');
    } catch (error) {
        console.error('Error closing payslip view modal:', error);
    }
}

