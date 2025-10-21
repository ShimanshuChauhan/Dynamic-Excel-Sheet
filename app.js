import express from 'express';
import morgan from 'morgan';
import ExcelJS from 'exceljs';

const app = express();

// Middleware
app.use(express.json());
if (process.env.NODE_ENV === 'development') app.use(morgan('dev'));

// Route for generating the Excel file
app.get('/generate-excel', async (req, res) => {
  try {
    const workbook = new ExcelJS.Workbook();
    const mainSheet = workbook.addWorksheet('Employee Data');
    const centersSheet = workbook.addWorksheet('Centers');
    const dataSheet = workbook.addWorksheet('Data');

    // Define your department and roles data
    const departments = ['IT', 'Sales', 'HR', 'Finance', 'Marketing'];
    const roles = {
      IT: ['Developer', 'Senior Developer', 'Tech Lead', 'Manager', 'DevOps Engineer', 'QA Engineer'],
      Sales: ['Sales Executive', 'Sales Manager', 'Account Manager', 'Business Development'],
      HR: ['HR Recruiter', 'HR Manager', 'HR Generalist', 'Talent Acquisition'],
      Finance: ['Accountant', 'Financial Analyst', 'Finance Manager', 'Auditor'],
      Marketing: ['Marketing Executive', 'Marketing Manager', 'Content Writer', 'SEO Specialist']
    };

    // Define centers data - DYNAMIC
    const centersList = [
      "Machaxi AECS Sports Centre",
      "Machaxi Play9 Sports Centre",
      "Machaxi Sumukha Badminton Centre",
      "Machaxi Ahalya Sports Centre",
      "Machaxi JC Sports Centre",
      "User activity tracking",
      "User activity tracking 12",
      "Court Testing Academy"
    ];
    const yesNoOptions = ['Yes', 'No'];

    // Calculate dynamic positions
    const centersCount = centersList.length;
    const selectedCentersColumn = centersCount + 2; // Name column (1) + Center columns + Selected Centers column
    const selectedCentersColumnLetter = String.fromCharCode(64 + selectedCentersColumn);

    // ========== Setup Data Sheet ==========
    // Add departments in column A
    dataSheet.getCell('A1').value = 'Departments';
    departments.forEach((dept, index) => {
      dataSheet.getCell(`A${index + 2}`).value = dept;
    });

    // Add roles for each department in separate columns
    let columnIndex = 2;
    for (const [dept, roleList] of Object.entries(roles)) {
      const columnLetter = String.fromCharCode(64 + columnIndex);
      dataSheet.getCell(`${columnLetter}1`).value = dept;
      roleList.forEach((role, index) => {
        dataSheet.getCell(`${columnLetter}${index + 2}`).value = role;
      });
      columnIndex++;
    }

    // Add Yes/No options for centers validation
    const yesNoColumn = String.fromCharCode(64 + columnIndex);
    dataSheet.getCell(`${yesNoColumn}1`).value = 'YesNo';
    yesNoOptions.forEach((option, index) => {
      dataSheet.getCell(`${yesNoColumn}${index + 2}`).value = option;
    });

    // ========== Define Named Ranges ==========
    // Named range for departments
    workbook.definedNames.add(
      `Data!$A$2:$A$${departments.length + 1}`,
      'DepartmentList'
    );

    // Named range for each department's roles
    columnIndex = 2;
    for (const [dept, roleList] of Object.entries(roles)) {
      const columnLetter = String.fromCharCode(64 + columnIndex);
      workbook.definedNames.add(
        `Data!$${columnLetter}$2:$${columnLetter}$${roleList.length + 1}`,
        dept.replace(/\s+/g, '_')
      );
      columnIndex++;
    }

    // Named range for Yes/No options
    workbook.definedNames.add(
      `Data!$${yesNoColumn}$2:$${yesNoColumn}$3`,
      'YesNoList'
    );

    // ========== Setup Main Sheet (Employee Data) ==========
    // Add headers
    mainSheet.getRow(1).values = ['Name', 'Mobile Number', 'Employee Code', 'Department', 'Role', 'DOB', 'Gender', 'Centers'];

    // Style headers
    mainSheet.getRow(1).font = { bold: true, size: 12 };
    mainSheet.getRow(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFE0E0E0' }
    };
    mainSheet.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };

    // Set column widths
    mainSheet.getColumn(1).width = 25; // Name
    mainSheet.getColumn(2).width = 15; // Mobile Number
    mainSheet.getColumn(3).width = 15; // Employee Code
    mainSheet.getColumn(4).width = 20; // Department
    mainSheet.getColumn(5).width = 30; // Role
    mainSheet.getColumn(6).width = 12; // DOB
    mainSheet.getColumn(7).width = 10; // Gender
    mainSheet.getColumn(8).width = 40; // Centers

    // Add data validation and formulas for 100 rows
    const rowCount = 100;

    for (let i = 2; i <= rowCount + 1; i++) {
      // Department dropdown (Column D)
      mainSheet.getCell(`D${i}`).dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: ['DepartmentList'],
        showErrorMessage: true,
        errorStyle: 'error',
        errorTitle: 'Invalid Department',
        error: 'Please select a department from the list'
      };

      // Role dropdown (Column E) - dependent on Department
      mainSheet.getCell(`E${i}`).dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: [`INDIRECT(SUBSTITUTE(D${i}," ","_"))`],
        showErrorMessage: true,
        errorStyle: 'error',
        errorTitle: 'Invalid Role',
        error: 'Please select a valid role for the chosen department'
      };

      // Gender dropdown (Column G)
      mainSheet.getCell(`G${i}`).dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: ['"Male,Female,Other"'],
        showErrorMessage: true,
        errorStyle: 'error',
        errorTitle: 'Invalid Gender',
        error: 'Please select a gender from the list'
      };

      // Centers column (Column H) - DYNAMIC formula to pull from Centers sheet
      mainSheet.getCell(`H${i}`).value = {
        formula: `Centers!$${selectedCentersColumnLetter}${i}`,
        result: ''
      };
    }

    // Lock the Centers column (Column H) in Employee Data sheet
    mainSheet.getColumn(8).protection = { locked: true };

    // ========== Setup Centers Sheet - DYNAMIC ==========
    // Build headers dynamically
    const centersHeaders = ['Name', ...centersList, 'Selected Centers'];
    centersSheet.getRow(1).values = centersHeaders;

    // Style headers
    centersSheet.getRow(1).font = { bold: true, size: 12 };
    centersSheet.getRow(1).fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFB4C7E7' }
    };
    centersSheet.getRow(1).alignment = { vertical: 'middle', horizontal: 'center' };

    // Set column widths dynamically
    centersSheet.getColumn(1).width = 25; // Name
    for (let i = 2; i <= centersCount + 1; i++) {
      centersSheet.getColumn(i).width = 1
      2; // Center columns
    }
    centersSheet.getColumn(selectedCentersColumn).width = 40; // Selected Centers

    // Add formulas and validation for 100 rows
    for (let i = 2; i <= rowCount + 1; i++) {
      // Name column (Column A) - Reference from Employee Data sheet
      centersSheet.getCell(`A${i}`).value = {
        formula: `'Employee Data'!A${i}`,
        result: ''
      };

      // Center columns (B to centersCount+1) - Yes/No dropdowns - DYNAMIC
      for (let col = 2; col <= centersCount + 1; col++) {
        const colLetter = String.fromCharCode(64 + col);
        centersSheet.getCell(`${colLetter}${i}`).dataValidation = {
          type: 'list',
          allowBlank: true,
          formulae: ['YesNoList'],
          showErrorMessage: true,
          errorStyle: 'error',
          errorTitle: 'Invalid Selection',
          error: 'Please select Yes or No'
        };
      }

      // Selected Centers column - DYNAMIC formula to combine selected centers
      // Build the formula dynamically based on number of centers
      let formulaParts = [];
      for (let col = 2; col <= centersCount + 1; col++) {
        const colLetter = String.fromCharCode(64 + col);
        const centerName = centersList[col - 2];
        const separator = col === centersCount + 1 ? '' : ', '; // No comma after last center
        formulaParts.push(`IF(${colLetter}${i}="Yes","${centerName}${separator}","")`);
      }

      const dynamicFormula = `TRIM(${formulaParts.join('&')})`;

      centersSheet.getCell(`${selectedCentersColumnLetter}${i}`).value = {
        formula: dynamicFormula,
        result: ''
      };
    }

    // Lock the Name and Selected Centers columns in Centers sheet - DYNAMIC
    centersSheet.getColumn(1).protection = { locked: true };
    centersSheet.getColumn(selectedCentersColumn).protection = { locked: true };

    // Unlock the editable columns in Centers sheet (Center columns) - DYNAMIC
    for (let col = 2; col <= centersCount + 1; col++) {
      for (let i = 2; i <= rowCount + 1; i++) {
        const colLetter = String.fromCharCode(64 + col);
        centersSheet.getCell(`${colLetter}${i}`).protection = { locked: false };
      }
    }

    // Unlock editable columns in Employee Data sheet (all except Centers column)
    for (let col = 1; col <= 7; col++) {
      for (let i = 2; i <= rowCount + 1; i++) {
        const colLetter = String.fromCharCode(64 + col);
        mainSheet.getCell(`${colLetter}${i}`).protection = { locked: false };
      }
    }

    // Protect both sheets to enforce the locking
    await mainSheet.protect('', {
      selectLockedCells: true,
      selectUnlockedCells: true,
      formatCells: false,
      formatColumns: false,
      formatRows: false,
      insertRows: false,
      insertColumns: false,
      deleteRows: false,
      deleteColumns: false
    });

    await centersSheet.protect('', {
      selectLockedCells: true,
      selectUnlockedCells: true,
      formatCells: false,
      formatColumns: false,
      formatRows: false,
      insertRows: false,
      insertColumns: false,
      deleteRows: false,
      deleteColumns: false
    });

    // Hide the data sheet (optional but recommended)
    dataSheet.state = 'hidden';

    // ========== Send File as Response ==========
    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      'attachment; filename=employee-data-template.xlsx'
    );

    await workbook.xlsx.write(res);
    res.end();

  } catch (error) {
    console.error('Error generating Excel file:', error);
    res.status(500).json({
      error: 'Failed to generate Excel file',
      message: error.message
    });
  }
});

// Default route
app.get('/', (req, res) => {
  res.send('Server is running');
});

export default app;