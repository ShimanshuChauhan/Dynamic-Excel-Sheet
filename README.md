# Dynamic Excel Sheet Generator

A robust Node.js backend template built with Express.js, designed for generating dynamic Excel sheets using ExcelJS, featuring comprehensive error handling, middleware setup, and MongoDB integration for storing templates or data.

## Table of Contents

- [Features](#features)
- [Prerequisites](#prerequisites)
- [Installation & Setup](#installation--setup)
- [Configuration](#configuration)
- [Usage](#usage)
- [Project Structure](#project-structure)
- [Error Handling](#error-handling)
- [Available Scripts](#available-scripts)
- [Dependencies](#dependencies)
- [Next Steps](#next-steps)
- [Contributing](#contributing)

## Features

- Express.js framework for building RESTful APIs
- ExcelJS for creating dynamic Excel spreadsheets
- MongoDB integration with Mongoose ODM
- Comprehensive error handling with custom error classes
- Environment-based configuration using dotenv
- Development logging with Morgan
- Async error handling utilities
- Production-ready error responses

## Prerequisites

- Node.js (version 14 or higher)
- npm (Node Package Manager)
- MongoDB (local installation or MongoDB Atlas account)

## Installation & Setup

Clone the repository and enter the folder:

```bash
git clone https://github.com/ShimanshuChauhan/dynamic-excel-generator.git
cd dynamic-excel-generator
```

Install dependencies:

```bash
npm install
```

Create environment configuration file:

```bash
touch config.env
```

Add environment variables in `config.env`:

```env
NODE_ENV=development
PORT=3000
DATABASE_URI=mongodb+srv://username:<PASSWORD>@cluster0.mongodb.net/?retryWrites=true&w=majority
```

Replace `<PASSWORD>` with your MongoDB password.  
`NODE_ENV` can be `development` or `production`.  
`PORT` is the server port (default 3000).  
`DATABASE_URI` is your MongoDB connection string.

## Usage

Start the server:

```bash
node server.js
```

Server will run at:

```
http://localhost:3000/
```

### API Endpoints

| Method | Endpoint          | Description                                             |
| ------ | ----------------- | ------------------------------------------------------- |
| GET    | `/`               | Returns "Server is running"                             |
| POST   | `/generate-excel` | Accepts JSON data and returns a downloadable Excel file |

Example request payload:

```json
{
	"sheetName": "SalesData",
	"columns": ["Product", "Quantity", "Price"],
	"data": [
		["Laptop", 10, 900],
		["Phone", 20, 500]
	]
}
```

### Example Output (Excel Sheet)

| Product | Quantity | Price |
| ------- | -------- | ----- |
| Laptop  | 10       | 900   |
| Phone   | 20       | 500   |

This mapping is automatically generated from your JSON payload using ExcelJS.

## Project Structure

```
dynamic-excel-generator/
├── server.js                 # Main server file with DB connection
├── app.js                    # Express app setup
├── package.json              # Dependencies & scripts
├── config.env                # Environment variables
├── controller/
│   └── excelController.js    # Excel generation logic
├── routes/
│   └── excelRoutes.js        # API routes for Excel
└── utils/
    ├── appError.js           # Custom error class
    └── catchAsync.js         # Async error handling
```

## Error Handling

**Custom Error Class (`AppError`):**

```javascript
import AppError from './utils/appError.js';

const error = new AppError('Resource not found', 404);
```

**Async Error Handling (`catchAsync`):**

```javascript
import catchAsync from './utils/catchAsync.js';

app.post(
	'/generate-excel',
	catchAsync(async (req, res, next) => {
		// Excel generation logic
	})
);
```

**Error Environments:**

- **Development:** Detailed error info
- **Production:** Generic messages

## Available Scripts

Add to `package.json`:

```json
"scripts": {
  "start": "nodemon server.js",
  "test": "echo \"Error: no test specified\" && exit 1"
}
```

Run the project:

```bash
npm start
```

## Dependencies

| Package  | Purpose                |
| -------- | ---------------------- |
| express  | Web framework          |
| mongoose | MongoDB ODM            |
| dotenv   | Environment variables  |
| exceljs  | Excel file generation  |
| morgan   | Logging                |
| nodemon  | Dev server auto-reload |

Install all dependencies at once:

```bash
npm install express mongoose dotenv exceljs morgan nodemon
```

## Next Steps

- Add more API routes for different Excel templates
- Add validation for request data (Joi / express-validator)
- Implement authentication if required (JWT)
- Add unit and integration tests
- Deploy to cloud (Render, Railway, Heroku, or Vercel)

## Contributing

1. Fork the repository
2. Create a feature branch
3. Commit your changes
4. Push to your branch
5. Open a Pull Request

---

**Happy coding! 🎉**
