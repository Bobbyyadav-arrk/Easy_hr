import { chromium } from "playwright";
import xlsx from "xlsx";
import dotenv from "dotenv";
import readline from "readline";

dotenv.config();

const EASYHR_LOGIN_URL = "https://arrkgroup.easyhrworld.com/employee";
const EASYHR_TIMESHEET_URL = "https://arrkgroup.easyhrworld.com/timesheet/timesheet";

// Parse time from format like "(10:00–10:15)" or "(15:30-16:30)"
function parseTimeRange(text) {
  const match = text.match(/\((\d{1,2}:\d{2})[–-](\d{1,2}:\d{2})\)/);
  if (match) {
    return { startTime: match[1], endTime: match[2] };
  }
  return null;
}

// Read timesheet data from Excel and expand into individual task entries
function loadTimesheetData() {
  const workbook = xlsx.readFile("./Timesheet.xlsx");
  const sheetName = "Daily Summary";
  const sheet = workbook.Sheets[sheetName];
  const rawData = xlsx.utils.sheet_to_json(sheet, { header: 1 });

  const allEntries = [];

  const rows = rawData
    .slice(2)
    .filter(row => {
      const dateCell = row[0];
      if (!dateCell || typeof dateCell !== "string") return false;
      return /^\d{2}\/\d{2}\/\d{4}$/.test(dateCell);
    })
    .filter(row => {
      const totalHours = row[8];
      return totalHours && typeof totalHours === "number" && totalHours > 0;
    });

  for (const row of rows) {
    const date = row[0];
    const dayStart = row[2]; // Overall start time (e.g., "08:30")
    const dayEnd = row[3];   // Overall end time
    const devHours = row[4]; // Dev hours
    const standupHours = row[5]; // Standup hours (0.25 = 15 min)
    const abiStandupHours = row[6]; // ABI standup hours (0.5 = 30 min)
    const deepdiveHours = row[7]; // Deepdive hours (1 = 1 hour)
    const summary = row[9] || "";

    // Split summary by "|" to get individual tasks
    const taskParts = summary.split('|').map(s => s.trim());

    // First part is usually the main development task
    const devTask = taskParts[0] || `Development work on ${date}`;
    
    // Find meetings in the summary
    const standupPart = taskParts.find(p => p.toLowerCase().includes('internal standup') || p.toLowerCase().includes('daily standup'));
    const abiPart = taskParts.find(p => p.toLowerCase().includes('abi standup'));
    const deepdivePart = taskParts.find(p => p.toLowerCase().includes('deepdive'));

    // Calculate dev task end time based on when first meeting starts
    // Default times if not specified in summary
    const standupTime = standupPart ? parseTimeRange(standupPart) : null;
    const abiTime = abiPart ? parseTimeRange(abiPart) : null;
    const deepdiveTime = deepdivePart ? parseTimeRange(deepdivePart) : null;

    // Add main development task entry - calculate end time
    // Dev ends before first meeting (standup at 10:00)
    if (devHours && devHours !== "—" && typeof devHours === 'number') {
      const devEndTime = standupTime ? standupTime.startTime : dayEnd;
      allEntries.push({
        date,
        startTime: dayStart,
        endTime: devEndTime,
        taskType: "justask", // Development work
        notes: devTask,
        hours: devHours
      });
    }

    // Add Daily Internal Standup entry
    if (standupHours && standupHours !== "—" && typeof standupHours === 'number' && standupHours > 0) {
      const times = standupTime || { startTime: "10:00", endTime: "10:15" };
      allEntries.push({
        date,
        startTime: times.startTime,
        endTime: times.endTime,
        taskType: "meeting",
        notes: standupPart || "Daily Internal Standup",
        hours: standupHours
      });
    }

    // Add ABI Standup entry
    if (abiStandupHours && abiStandupHours !== "—" && typeof abiStandupHours === 'number' && abiStandupHours > 0) {
      const times = abiTime || { startTime: "15:00", endTime: "15:30" };
      allEntries.push({
        date,
        startTime: times.startTime,
        endTime: times.endTime,
        taskType: "meeting",
        notes: abiPart || "ABI Standup Meeting",
        hours: abiStandupHours
      });
    }

    // Add Technical Deepdive entry
    if (deepdiveHours && deepdiveHours !== "—" && typeof deepdiveHours === 'number' && deepdiveHours > 0) {
      const times = deepdiveTime || { startTime: "15:30", endTime: "16:30" };
      allEntries.push({
        date,
        startTime: times.startTime,
        endTime: times.endTime,
        taskType: "meeting",
        notes: deepdivePart || "Technical Deepdive Meeting",
        hours: deepdiveHours
      });
    }
  }

  console.log(`📊 Loaded ${allEntries.length} individual task entries from ${rows.length} days\n`);
  
  // Show summary
  const byType = {};
  for (const e of allEntries) {
    byType[e.taskType] = (byType[e.taskType] || 0) + 1;
  }
  console.log(`   Task breakdown: ${Object.entries(byType).map(([k,v]) => `${k}: ${v}`).join(', ')}\n`);
  
  return allEntries;
}

function prompt(question) {
  const rl = readline.createInterface({ input: process.stdin, output: process.stdout });
  return new Promise(resolve => {
    rl.question(question, answer => {
      rl.close();
      resolve(answer);
    });
  });
}

async function main() {
  const email = process.env.EASYHR_EMAIL;
  const password = process.env.EASYHR_PASSWORD;

  if (!email || !password) {
    console.error("❌ Missing credentials! Add EASYHR_EMAIL and EASYHR_PASSWORD to your .env file");
    process.exit(1);
  }

  const timesheetEntries = loadTimesheetData();

  console.log("🚀 Starting Easy HR automation...\n");

  const browser = await chromium.launch({
    headless: false,
    slowMo: 300
  });

  const context = await browser.newContext({ viewport: { width: 1280, height: 800 } });
  const page = await context.newPage();

  try {
    // =====================================================
    // STEP 1: LOGIN
    // =====================================================
    console.log("📝 Step 1: Logging into Easy HR...");
    await page.goto(EASYHR_LOGIN_URL);
    await page.waitForLoadState("networkidle");

    // Check for email radio button
    const emailRadio = page.locator('input[type="radio"][value="email"]');
    if (await emailRadio.isVisible({ timeout: 2000 })) {
      await emailRadio.click();
      await page.waitForTimeout(500);
    }

    // Fill email/username
    const emailInput = page.locator('input[type="text"]:visible').first();
    await emailInput.fill(email);
    console.log("   ✓ Entered email");

    // Fill password
    const passwordInput = page.locator('input[type="password"]:visible').first();
    await passwordInput.fill(password);
    console.log("   ✓ Entered password");

    // Click login button
    const loginBtn = page.locator('button[type="submit"], input[type="submit"], button:has-text("Login"), button:has-text("Sign")').first();
    await loginBtn.click();
    
    await page.waitForLoadState("networkidle");
    await page.waitForTimeout(3000);
    console.log("✅ Logged in!\n");

    // =====================================================
    // STEP 2: NAVIGATE TO TIMESHEET
    // =====================================================
    console.log("📝 Step 2: Navigating to timesheet page...");
    await page.goto(EASYHR_TIMESHEET_URL);
    await page.waitForLoadState("networkidle");
    await page.waitForTimeout(2000);
    console.log("✅ On timesheet page!\n");

    // Take screenshot
    await page.screenshot({ path: "timesheet_page.png", fullPage: true });

    // Debug: Print page URL and check for iframes
    console.log(`   Page URL: ${page.url()}`);
    const frames = page.frames();
    console.log(`   Number of frames: ${frames.length}`);
    
    // Debug: List all visible input fields
    const inputs = await page.locator('input:visible').all();
    console.log(`   Visible inputs: ${inputs.length}`);
    for (let inp of inputs.slice(0, 5)) {
      const id = await inp.getAttribute('id').catch(() => '');
      const name = await inp.getAttribute('name').catch(() => '');
      console.log(`     - input id="${id}" name="${name}"`);
    }

    console.log("⏸️  PAUSED: Press Enter to start filling entries...\n");
    await prompt("");

    // =====================================================
    // STEP 3: FILL TIMESHEET ENTRIES
    // =====================================================
    console.log("📝 Step 3: Filling timesheet entries...\n");
    
    // You can change this to skip already-filled entries
    const START_FROM_INDEX = 0; // Start from beginning for new multi-task entries
    
    const savedEntries = [];
    
    for (let i = START_FROM_INDEX; i < timesheetEntries.length; i++) {
      const entry = timesheetEntries[i];
      const [day, month, year] = entry.date.split('/');
      
      console.log(`\n  [${i + 1}/${timesheetEntries.length}] ${entry.date} | ${entry.startTime}-${entry.endTime} | ${entry.taskType}`);
      console.log(`     Notes: ${entry.notes?.substring(0, 50)}...`);

      try {
        // Step 1: Click on the date input field to open date picker
        // Wait for the input to be ready and try multiple times
        let datePickerOpened = false;
        
        for (let retry = 0; retry < 3; retry++) {
          try {
            // Wait for the date input to be ready
            await page.waitForSelector('#startdt', { state: 'visible', timeout: 5000 });
            const dateInput = page.locator('#startdt');
            await dateInput.click();
            await page.waitForTimeout(1500);
            
            // Check if datepicker opened
            const pickerSelectors = ['.datetimepicker', '.datepicker', '[class*="datepicker"]'];
            for (const selector of pickerSelectors) {
              const picker = page.locator(selector).first();
              if (await picker.isVisible({ timeout: 500 })) {
                datePickerOpened = true;
                if (i === 0) {
                  await page.screenshot({ path: 'after_date_click.png' });
                  console.log(`     📸 Screenshot: after_date_click.png`);
                }
                console.log(`     ✓ Datepicker opened (${selector})`);
                break;
              }
            }
            if (datePickerOpened) break;
          } catch (e) {
            console.log(`     Retry ${retry + 1}: ${e.message.split('\n')[0]}`);
            await page.waitForTimeout(1000);
          }
        }

        if (!datePickerOpened) {
          console.log(`     ⚠️ Datepicker not detected, skipping...`);
          continue;
        }

        // Step 2: Navigate to the correct month in the date picker
        const monthNames = ['January', 'February', 'March', 'April', 'May', 'June', 
                           'July', 'August', 'September', 'October', 'November', 'December'];
        const targetMonth = monthNames[parseInt(month) - 1];

        // Keep clicking prev until we reach the target month
        for (let nav = 0; nav < 12; nav++) {
          // Check current month display - try multiple selectors for the header
          const switchSelectors = [
            '.datetimepicker .switch',
            '.datetimepicker-days .switch',
            '.datepicker-switch',
            '.picker-switch',
            'th.switch',
            '.datetimepicker th:nth-child(2)'
          ];
          
          let currentDisplay = '';
          for (const sel of switchSelectors) {
            try {
              const switchBtn = page.locator(sel).first();
              if (await switchBtn.isVisible({ timeout: 300 })) {
                currentDisplay = await switchBtn.textContent();
                break;
              }
            } catch (e) {}
          }
          
          console.log(`     Current month display: "${currentDisplay}"`);
          
          if (currentDisplay.includes(targetMonth) && currentDisplay.includes(year)) {
            console.log(`     ✓ On correct month: ${targetMonth} ${year}`);
            break;
          }

          // Click prev to go back
          const prevSelectors = [
            '.datetimepicker .prev',
            '.datetimepicker-days .prev',
            'th.prev',
            '.datepicker .prev'
          ];
          
          let prevClicked = false;
          for (const sel of prevSelectors) {
            try {
              const prevBtn = page.locator(sel).first();
              if (await prevBtn.isVisible({ timeout: 300 })) {
                await prevBtn.click();
                await page.waitForTimeout(400);
                prevClicked = true;
                break;
              }
            } catch (e) {}
          }
          
          if (!prevClicked) {
            console.log(`     ⚠️ Could not find prev button`);
            break;
          }
        }

        // Step 3: Click on the correct day
        const dayNum = parseInt(day);
        // Find days that are not from prev/next month
        const daySelectors = [
          `.datetimepicker-days td.day:not(.old):not(.new):not(.disabled)`,
          `.datetimepicker td.day:not(.old):not(.new)`,
          `.datepicker-days td.day:not(.old):not(.new)`,
          `td.day:not(.old):not(.new)`
        ];
        
        let dayClicked = false;
        for (const selector of daySelectors) {
          try {
            const allDays = await page.locator(selector).all();
            for (const d of allDays) {
              const text = (await d.textContent()).trim();
              if (text === dayNum.toString()) {
                await d.click();
                await page.waitForTimeout(1000);
                dayClicked = true;
                console.log(`     ✓ Selected day: ${dayNum}`);
                break;
              }
            }
            if (dayClicked) break;
          } catch (e) {}
        }
        
        if (!dayClicked) {
          console.log(`     ⚠️ Could not select day ${dayNum}`);
        }

        // Step 4: Click the + button to add entry for this date
        await page.waitForTimeout(500);
        const plusBtn = page.locator('#btn_add_timesheet');
        await plusBtn.click();
        await page.waitForTimeout(2000); // Wait longer for form to fully load
        console.log(`     ✓ Opened entry form`);

        // All dropdowns are Select2 - set values via JavaScript
        
        // Select Client - set first available option (index 1)
        const clientSet = await page.evaluate(() => {
          const select = document.querySelector('#client, select[name="client"]');
          if (select && select.options.length > 1) {
            select.value = select.options[1].value;
            const event = new Event('change', { bubbles: true });
            select.dispatchEvent(event);
            if (window.$ && window.$.fn.select2) {
              $(select).val(select.options[1].value).trigger('change');
            }
            return select.options[1].text;
          }
          return null;
        });
        if (clientSet) {
          console.log(`     ✓ Selected Client: ${clientSet}`);
        }
        await page.waitForTimeout(500);

        // Select Project - set first available option (index 1)
        const projectSet = await page.evaluate(() => {
          const select = document.querySelector('#project, select[name="project"]');
          if (select && select.options.length > 1) {
            select.value = select.options[1].value;
            const event = new Event('change', { bubbles: true });
            select.dispatchEvent(event);
            if (window.$ && window.$.fn.select2) {
              $(select).val(select.options[1].value).trigger('change');
            }
            return select.options[1].text;
          }
          return null;
        });
        if (projectSet) {
          console.log(`     ✓ Selected Project: ${projectSet}`);
        }
        await page.waitForTimeout(1000); // Wait for task dropdown to populate

        // Select Task - use entry.taskType ("justask" or "meeting")
        const taskKeyword = entry.taskType || "justask";
        
        // Select2 task mapping
        const taskValueMap = {
          "justask": "132",  // "Just Ask - [Senior Software Engineer]"
          "meeting": "62"    // "Meetings"
        };
        
        const taskValue = taskValueMap[taskKeyword] || "132";
        
        // Set Select2 value via JavaScript
        const taskSet = await page.evaluate((val) => {
          const select = document.querySelector('#project_task');
          if (select) {
            select.value = val;
            // Trigger change event for Select2
            const event = new Event('change', { bubbles: true });
            select.dispatchEvent(event);
            // Also try jQuery trigger if available
            if (window.$ && window.$.fn.select2) {
              $(select).val(val).trigger('change');
            }
            return true;
          }
          return false;
        }, taskValue);
        
        if (taskSet) {
          const taskName = taskKeyword === "meeting" ? "Meetings" : "Just Ask";
          console.log(`     ✓ Selected Task: ${taskName}`);
        } else {
          console.log(`     ⚠️ Could not set task dropdown`);
        }
        
        await page.waitForTimeout(300);

        // Set Start Time - it's a text input with bootstrap-timepicker (#start_time)
        const startTime = entry.startTime || "9:00";
        const startTimeInput = page.locator('#start_time, input[name="start_time"]').first();
        if (await startTimeInput.isVisible({ timeout: 2000 })) {
          // Clear and type the time directly
          await startTimeInput.click();
          await page.waitForTimeout(300);
          await startTimeInput.fill(''); // Clear first
          await startTimeInput.fill(startTime);
          await page.waitForTimeout(300);
          // Click outside to close the timepicker popup
          await page.keyboard.press('Tab');
          await page.waitForTimeout(300);
          console.log(`     ✓ Set start time: ${startTime}`);
        } else {
          console.log(`     ⚠️ Could not find start time input`);
        }

        // Set End Time - it's a text input with bootstrap-timepicker (#end_time)
        const endTime = entry.endTime || "18:00";
        const endTimeInput = page.locator('#end_time, input[name="end_time"]').first();
        if (await endTimeInput.isVisible({ timeout: 2000 })) {
          await endTimeInput.click();
          await page.waitForTimeout(300);
          await endTimeInput.fill(''); // Clear first
          await endTimeInput.fill(endTime);
          await page.waitForTimeout(300);
          await page.keyboard.press('Tab');
          await page.waitForTimeout(300);
          console.log(`     ✓ Set end time: ${endTime}`);
        } else {
          console.log(`     ⚠️ Could not find end time input`);
        }

        // Fill notes/description - use entry.notes
        const notesField = page.locator('textarea:visible, input[placeholder*="note" i]:visible').first();
        if (await notesField.isVisible({ timeout: 1000 })) {
          await notesField.fill(entry.notes || `Work on ${entry.date}`);
          console.log(`     ✓ Filled notes`);
        }

        // Click Save button - try multiple selectors
        const saveSelectors = [
          '#btn_save_timesheet',
          'button#btn_save_timesheet',
          'button:has-text("Save")',
          'button.btn-success:has-text("Save")',
          'input[type="submit"][value*="Save"]',
          'button[type="submit"]',
          '.btn-success'
        ];
        
        let saved = false;
        for (const selector of saveSelectors) {
          try {
            const saveBtn = page.locator(selector).first();
            if (await saveBtn.isVisible({ timeout: 2000 })) {
              await saveBtn.click();
              await page.waitForTimeout(2500);
              saved = true;
              console.log(`     ✅ Entry saved!`);
              break;
            }
          } catch (e) {}
        }
        
        if (!saved) {
          console.log(`     ⚠️ Could not find Save button`);
          await page.screenshot({ path: `no_save_${i + 1}.png` });
        } else {
          savedEntries.push(`${entry.date} ${entry.startTime}-${entry.endTime}`);
        }

        // After saving, wait for any modal/alert to dismiss and page to settle
        await page.waitForTimeout(1500);
        
        // Try to dismiss any alert/modal that might appear
        try {
          const closeBtn = page.locator('.close, button.close, [aria-label="Close"], .modal .btn-close').first();
          if (await closeBtn.isVisible({ timeout: 1000 })) {
            await closeBtn.click();
            await page.waitForTimeout(500);
          }
        } catch (e) {}
        
        // Press Escape to close any modals
        await page.keyboard.press('Escape');
        await page.waitForTimeout(500);
        
        // Wait for page to be ready
        await page.waitForLoadState('networkidle').catch(() => {});
        await page.waitForTimeout(1000);

      } catch (err) {
        const errMsg = err.message.split('\n')[0];
        console.log(`     ❌ Error: ${errMsg}`);
        
        // Check if browser/page was closed
        if (errMsg.includes('closed') || errMsg.includes('Target page')) {
          console.log(`\n⚠️ Browser was closed!`);
          console.log(`   ✅ Saved entries: ${savedEntries.join(', ')}`);
          console.log(`   ❌ Remaining: ${timesheetEntries.length - savedEntries.length} entries`);
          console.log(`\n   To resume, set START_FROM_INDEX = ${savedEntries.length} in the script`);
          break;
        }
        
        try {
          await page.screenshot({ path: `error_${i + 1}.png` });
        } catch (e) {}
        
        // Try to close any modal and continue
        try {
          await page.keyboard.press('Escape');
          await page.waitForTimeout(500);
        } catch (e) {}
      }
    }
    
    console.log(`\n📊 Summary: ${savedEntries.length} entries saved`);
    if (savedEntries.length > 0) {
      console.log(`   Dates: ${savedEntries.join(', ')}`);
    }

    console.log("\n🎉 Timesheet automation complete!");
    console.log("Press Enter to close browser...");
    await prompt("");

  } catch (error) {
    console.error("❌ Error:", error.message);
    await page.screenshot({ path: "error_screenshot.png" });
  } finally {
    await browser.close();
  }
}

main();
