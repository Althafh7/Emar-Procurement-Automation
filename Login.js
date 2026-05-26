require('dotenv').config();

const { chromium } = require('playwright');

const ExcelJS = require('exceljs');

(async () => {

  // =====================================================
  // LAUNCH BROWSER
  // =====================================================

  const browser = await chromium.launch({

    headless: false,

    slowMo: 500

  });

  // =====================================================
  // CREATE BROWSER CONTEXT
  // =====================================================

  const context = await browser.newContext({

    ignoreHTTPSErrors: true

  });

  const page = await context.newPage();

  // =====================================================
  // EXCEL SETUP
  // =====================================================

  const workbook = new ExcelJS.Workbook();

  const worksheet =
    workbook.addWorksheet('Test Results');

  worksheet.columns = [

    {
      header: 'Test Case',
      key: 'testcase',
      width: 40
    },

    {
      header: 'Status',
      key: 'status',
      width: 20
    },

    {
      header: 'Remarks',
      key: 'remarks',
      width: 60
    }

  ];

  try {

    // =====================================================
    // TEST CASE 1 - OPEN LOGIN PAGE
    // =====================================================

    try {

      console.log(
        '\nOpening Login Page...'
      );

      await page.goto(

        'http://129.154.33.201:5173/login',

        {

          waitUntil: 'domcontentloaded',

          timeout: 60000

        }

      );

      worksheet.addRow({

        testcase: 'Open Login Page',

        status: 'PASS',

        remarks:
          'Login page opened successfully'

      });

      console.log(
        'Login page opened successfully'
      );

    }
    catch(error) {

      worksheet.addRow({

        testcase: 'Open Login Page',

        status: 'FAIL',

        remarks: error.message

      });

      console.log(error);

    }

    // =====================================================
    // TEST CASE 2 - USERNAME FIELD VALIDATION
    // =====================================================

    try {

      console.log(
        '\nValidating Username Field...'
      );

      await page.waitForSelector(

        'input[autocomplete="username"]',

        {

          timeout: 10000

        }

      );

      worksheet.addRow({

        testcase:
          'Username Field Validation',

        status: 'PASS',

        remarks:
          'Username field exists'

      });

      console.log(
        'Username field exists'
      );

    }
    catch(error) {

      worksheet.addRow({

        testcase:
          'Username Field Validation',

        status: 'FAIL',

        remarks: error.message

      });

      console.log(error);

    }

    // =====================================================
    // TEST CASE 3 - PASSWORD FIELD VALIDATION
    // =====================================================

    try {

      console.log(
        '\nValidating Password Field...'
      );

      await page.waitForSelector(

        'input[type="password"]',

        {

          timeout: 10000

        }

      );

      worksheet.addRow({

        testcase:
          'Password Field Validation',

        status: 'PASS',

        remarks:
          'Password field exists'

      });

      console.log(
        'Password field exists'
      );

    }
    catch(error) {

      worksheet.addRow({

        testcase:
          'Password Field Validation',

        status: 'FAIL',

        remarks: error.message

      });

      console.log(error);

    }

    // =====================================================
    // TEST CASE 4 - LOGIN TEST
    // =====================================================

    try {

      console.log(
        '\nExecuting Login Test...'
      );

      // Enter Username
      await page.fill(

        'input[autocomplete="username"]',

        process.env.APP_USERNAME

      );

      // Enter Password
      await page.fill(

        'input[type="password"]',

        process.env.APP_PASSWORD

      );

      // Click Login Button
      await page.click(

        'button[type="submit"]'

      );

      // Wait after login
      await page.waitForTimeout(5000);

      // Validate login
      const currentUrl =
        page.url();

      if (

        !currentUrl.includes('/login')

      ) {

        worksheet.addRow({

          testcase: 'Login Test',

          status: 'PASS',

          remarks:
            'Login successful'

        });

        console.log(
          'Login successful'
        );

      }
      else {

        worksheet.addRow({

          testcase: 'Login Test',

          status: 'FAIL',

          remarks:
            'Still on login page'

        });

        console.log(
          'Login failed'
        );

      }

    }
    catch(error) {

      worksheet.addRow({

        testcase: 'Login Test',

        status: 'FAIL',

        remarks: error.message

      });

      console.log(error);

    }

    // =====================================================
    // SAVE EXCEL REPORT
    // =====================================================

    await workbook.xlsx.writeFile(

      'Test_Report.xlsx'

    );

    console.log(
      '\nExcel Report Generated Successfully'
    );

  }
  catch(error) {

    console.log(
      '\nFramework Error'
    );

    console.log(error);

  }
  finally {

    // =====================================================
    // CLOSE BROWSER
    // =====================================================

    await browser.close();

    console.log(
      '\nBrowser Closed'
    );

  }

})();