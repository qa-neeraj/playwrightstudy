const { test } = require('@playwright/test');
const ExcelJS = require('exceljs');

test('Copy Google page text into Excel', async ({ page }) => {

    // Open Google
    await page.goto('https://www.google.com');

    // Wait for page to load
    await page.waitForLoadState('networkidle');

    // Get all visible text from page
    const pageText = await page.locator('body').innerText();

    // Print in terminal
    console.log("=========== GOOGLE PAGE TEXT ===========");
    console.log(pageText);

    // Create Excel Workbook
    const workbook = new ExcelJS.Workbook();

    // Create Sheet
    const worksheet = workbook.addWorksheet('Google Text');

    // Split text into lines
    const lines = pageText.split('\n');

    // Add each line into Excel
    lines.forEach((line, index) => {
        worksheet.getCell(`A${index + 1}`).value = line;
    });

    // Save Excel
    await workbook.xlsx.writeFile('GoogleText.xlsx');

    console.log("\nExcel file created successfully.");
});