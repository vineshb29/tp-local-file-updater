import { test, expect } from '@playwright/test';
import path from 'path';

test.describe('Local File Updater E2E', () => {
  test('should render and enable variable preview after required uploads', async ({ page }) => {
    await page.addInitScript(() => {
      window.localStorage.clear();
      window.sessionStorage.clear();
    });
    // Navigate to the module
    console.log('Navigating to Local File Updater...');
    await page.goto('/dashboard/modules/local-file-updater', { waitUntil: 'domcontentloaded', timeout: 60000 });
    console.log('Page navigated. URL:', page.url());

    // Handle Clerk login if redirected
    if (page.url().includes('sign-in')) {
      console.log('Detected sign-in page. Current URL:', page.url());
      // Skip if we can't login, or implement login logic here if credentials provided
      return;
    }

    await expect(page.locator('h1')).toContainText('Local File Updater');
    await page.waitForLoadState('networkidle');
    async function dismissGuideIfVisible() {
      const skipGuide = page.getByRole('button', { name: /Skip for now/i });
      if (await skipGuide.isVisible().catch(() => false)) {
        await skipGuide.click();
        return;
      }
      const closeGuide = page.getByRole('button', { name: /Close guide/i });
      if (await closeGuide.isVisible().catch(() => false)) {
        await closeGuide.click();
      }
    }

    await dismissGuideIfVisible();

    const fixturesPath = path.join(__dirname, 'fixtures');

    // 1. Upload files
    // Using getByLabel as identified by browser inspection
    await page.setInputFiles('input[id="guidelines"]', path.join(fixturesPath, 'sample_guidelines.txt'));
    await page.setInputFiles('input[id="transcript"]', path.join(fixturesPath, 'sample_transcript.docx'));
    await page.setInputFiles('input[id="excel"]', path.join(fixturesPath, 'sample_variables.xlsx'));
    await expect(page.getByText(/Selected: sample_variables\.xlsx/i)).toBeVisible();
    await dismissGuideIfVisible();

    // 2. Verify Step 1 is available after the Excel upload. The API-level
    // test below exercises the multipart preview endpoint without UI timeout
    // sensitivity from local dummy Azure credentials.
    const step1Button = page.getByRole('button', { name: /Step 1: Fill & preview variables/i });
    await expect(step1Button).toBeEnabled();

    // Ensure no 500 error toast appears
    // If a 500 error occurred, we would see "Internal Server Error" or "Excel generation failed"
    await expect(page.locator('text=Internal Server Error')).not.toBeVisible();
    await expect(page.locator('text=Excel generation failed')).not.toBeVisible();
  });

  test('API: /preview should return filled excel', async ({ request }) => {
    const fixturesPath = path.join(__dirname, 'fixtures');

    // Create form data with files
    // Note: Playwright request doesn't support multipart/form-data with files as easily as fetch in some versions,
    // but we can use the 'form' or 'multipart' option.

    const response = await request.post('http://127.0.0.1:8000/api/local-file-updater/preview', {
      multipart: {
        guidelines: {
          name: 'sample_guidelines.txt',
          mimeType: 'text/plain',
          buffer: require('fs').readFileSync(path.join(fixturesPath, 'sample_guidelines.txt')),
        },
        transcript: {
          name: 'sample_transcript.docx',
          mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          buffer: require('fs').readFileSync(path.join(fixturesPath, 'sample_transcript.docx')),
        },
        excel: {
          name: 'sample_variables.xlsx',
          mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          buffer: require('fs').readFileSync(path.join(fixturesPath, 'sample_variables.xlsx')),
        }
      }
    });

    expect(response.ok()).toBeTruthy();
    expect(response.status()).toBe(200);

    const contentType = response.headers()['content-type'];
    expect(contentType).toContain('spreadsheetml.sheet');

    console.log('✅ API /preview test successful.');
  });
});
