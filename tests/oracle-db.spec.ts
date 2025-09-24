import { test } from "@playwright/test";
import oracledb from "oracledb";
import ExcelJS from "exceljs";

test("Fetch data from Oracle DB and export to Excel", async () => {
    let connection;

    try {
        // Connect to Oracle
        connection = await oracledb.getConnection({
            user: "admin",
            password: "Root@123",
            connectString: "localhost:1501/XE",
        });

        // Run SQL query
        const result = await connection.execute(
            `SELECT employee_id, first_name, last_name, department_id 
             FROM employees 
             FETCH FIRST 10 ROWS ONLY`
        );

        // Create Excel workbook
        const workbook = new ExcelJS.Workbook();
        const worksheet = workbook.addWorksheet("Employees");

        // Add column headers
        worksheet.addRow(result.metaData!.map(col => col.name));

        // Add data rows
        result.rows?.forEach(row => {
            worksheet.addRow(row);
        });

        // Save Excel file
        await workbook.xlsx.writeFile("employees.xlsx");
    } catch (err) {
        console.error("Error:", err);
    } finally {
        if (connection) {
            await connection.close();
        }
    }
});