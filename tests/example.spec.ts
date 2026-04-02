import { test, expect } from "@playwright/test";

test("Login page test - valid user", async ({ page }) => {
  // 1. Open your website
  await page.goto("https://internship-admin.vcandoit.in/");

  // 2. Enter username
  await page.getByLabel("E-mail / User ID").fill("adminuser@gmail.com");

  // 3. Enter password
  await page.getByRole("textbox", { name: "Password" }).fill("Password@123");

  // 4. Click login button
  await page.getByRole("button", { name: "Log in" }).click();

  // 5. Verify successful login (URL or dashboard element)
  await expect(page).toHaveURL(/app/);
});
