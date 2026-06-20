import java.io.FileInputStream;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.ss.usermodel.WorkbookFactory;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.testng.Assert;
import org.testng.annotations.Test;

public class OpenCartExcelTest {

    @Test
    public void registerUser() throws Exception {

        // Launch Browser
        WebDriver driver = new ChromeDriver();
        driver.manage().window().maximize();

        // Open URL
        driver.get("https://demo.opencart.com/");

        // Verify Title
        String actualTitle = driver.getTitle();
        Assert.assertEquals(actualTitle, "Your Store");

        // Read Excel File
        FileInputStream fis = new FileInputStream("TestData/UserDetails.xlsx");
        Workbook wb = WorkbookFactory.create(fis);
        Sheet sheet = wb.getSheet("Sheet1");

        Row row = sheet.getRow(1);

        String firstName = row.getCell(0).getStringCellValue();
        String lastName = row.getCell(1).getStringCellValue();
        String email = row.getCell(2).getStringCellValue();
        String telephone = row.getCell(3).toString();
        String password = row.getCell(4).getStringCellValue();
        String confirmPassword = row.getCell(5).getStringCellValue();

        // Click My Account
        driver.findElement(By.xpath("//span[text()='My Account']")).click();

        // Click Register
        driver.findElement(By.linkText("Register")).click();

        // Verify Register Account Page
        String registerPageText =
                driver.findElement(By.xpath("//h1")).getText();

        Assert.assertEquals(registerPageText, "Register Account");

        // Enter First Name
        driver.findElement(By.id("input-firstname"))
              .sendKeys(firstName);

        // Enter Last Name
        driver.findElement(By.id("input-lastname"))
              .sendKeys(lastName);

        // Enter Email
        driver.findElement(By.id("input-email"))
              .sendKeys(email);

        // Enter Telephone
        driver.findElement(By.id("input-telephone"))
              .sendKeys(telephone);

        // Enter Password
        driver.findElement(By.id("input-password"))
              .sendKeys(password);

        // Enter Confirm Password
        driver.findElement(By.id("input-confirm"))
              .sendKeys(confirmPassword);

        // Select Privacy Policy Checkbox
        driver.findElement(By.name("agree")).click();

        // Click Continue Button
        driver.findElement(By.xpath("//input[@value='Continue']"))
              .click();

        Thread.sleep(3000);

        // Close Excel
        wb.close();
        fis.close();

        // Close Browser
        driver.quit();
    }
}