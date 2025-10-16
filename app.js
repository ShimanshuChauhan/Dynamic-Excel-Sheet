import express from 'express';
import morgan from 'morgan';
import ExcelJS from 'exceljs';
import AppError from './utils/appError.js';
import globalErrorHandler from './controller/errorController.js';

const app = express();

// Middleware
app.use(express.json());
if (process.env.NODE_ENV === 'development') app.use(morgan('dev'));

app.get('/', (req, res) => {
  res.send('Server is running');
});

app.get('/download-template', async (req, res) => {
  try {
    // Replace this with your backend fetch
    const data = {
      HR: ['HR Intern', 'HR Manager'],
      Finance: ['Accountant', 'Finance Manager'],
      Engineering: ['Frontend Dev', 'Backend Dev', 'DevOps'],
    };

    const workbook = new ExcelJS.Workbook();

    // Main sheet
    const sheet = workbook.addWorksheet('Employee Data');
    sheet.columns = [
      { header: 'Name', key: 'name', width: 25 },
      { header: 'Department', key: 'department', width: 25 },
      { header: 'Role', key: 'role', width: 30 },
    ];

    // Hidden sheet for dropdown lists
    const dropdownSheet = workbook.addWorksheet('DropdownData');
    dropdownSheet.state = 'veryHidden';

    // Column A: Departments
    const departments = Object.keys(data);

    departments.forEach((dept, idx) => {
      dropdownSheet.getCell(`A${idx + 1}`).value = dept;
    });

    // Columns B, C, D... Roles per department
    let colIndex = 2; // B, C, D...
    const colMapping = {}; // map dept -> column letter
    for (const [dept, roles] of Object.entries(data)) {
      const colLetter = String.fromCharCode(64 + colIndex);
      colMapping[dept] = colLetter;
      roles.forEach((r, i) => {
        dropdownSheet.getCell(`${colLetter}${i + 1}`).value = r;
      });
      colIndex++;
    }

    console.log(colMapping);

    // Department dropdown: select from column A
    const deptRangeFormula = `'DropdownData'!$A$1:$A$${departments.length}`;
    for (let row = 2; row <= 100; row++) {
      sheet.getCell(`B${row}`).dataValidation = {
        type: 'list',
        allowBlank: false,
        formulae: [deptRangeFormula],
        showErrorMessage: true,
        errorTitle: 'Invalid Department',
        error: 'Please select a department from the list.',
      };
    }

    // Role dropdown: map department to its column using IF formula
    for (let row = 2; row <= 100; row++) {
      let formula = '';
      const parts = [];
      for (const dept of departments) {
        const colLetter = colMapping[dept];
        const roles = data[dept];
        parts.push(`IF($B${row}="${dept}",DropdownData!$${colLetter}$1:$${colLetter}$${roles.length}`);
      }
      // Combine IFs, final else is empty string
      formula = parts.join(',') + ', "")';
      sheet.getCell(`C${row}`).dataValidation = {
        type: 'list',
        allowBlank: true,
        formulae: [formula],
        showErrorMessage: true,
        errorTitle: 'Invalid Role',
        error: 'Please select a role corresponding to the selected department.',
      };
    }

    // Write workbook to buffer
    const buffer = await workbook.xlsx.writeBuffer();

    res.setHeader(
      'Content-Type',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    );
    res.setHeader(
      'Content-Disposition',
      'attachment; filename="Employee_Dynamic_Template.xlsx"'
    );
    res.setHeader('Content-Length', buffer.length);
    res.send(buffer);
  } catch (err) {
    console.error('Error generating template:', err);
    res.status(500).json({ error: 'Failed to generate template' });
  }
});

app.use(globalErrorHandler);

export default app;
