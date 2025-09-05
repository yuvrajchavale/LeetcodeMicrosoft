package testautomation;

import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.io.FileInputStream;
import java.io.IOException;
import java.time.Duration;

public class FillFormTest {
    public static void main(String[] args) throws IOException, Throwable {

    	
        // Excel path
        String excelPath = "D:\\Automation_Testing\\Letcode\\TestData\\FormData.xlsx";
        FileInputStream fis = new FileInputStream(excelPath);
        Workbook workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0);

        //Secure Browser
        ChromeOptions options = new ChromeOptions();
        options.setAcceptInsecureCerts(true);
        options.addArguments("--ignore-certificate-errors");
        options.addArguments("--allow-insecure-localhost");
        
        
        // Launch Chrome
        WebDriver driver = new ChromeDriver(options);
        driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
        driver.manage().window().maximize();
        driver.manage().deleteAllCookies();

        DataFormatter formatter = new DataFormatter();
        

        // Open form page
        driver.get("https://letcode.in/forms"); // replace with actual URL

        // Loop through Excel rows
        for (int i = 1; i <= sheet.getLastRowNum(); i++) {

            Row row = sheet.getRow(i);

            String firstName   = row.getCell(0).getStringCellValue();
            String lastName    = row.getCell(1).getStringCellValue();
            String email       = row.getCell(2).getStringCellValue();
            String countryCode = formatter.formatCellValue(row.getCell(3));
            String phone = formatter.formatCellValue(row.getCell(4));
            String address1    = row.getCell(5).getStringCellValue();
            String address2    = row.getCell(6).getStringCellValue();
            String state       = row.getCell(7).getStringCellValue();
            String postalCode  = row.getCell(8).getStringCellValue();
            String country     = row.getCell(9).getStringCellValue();
            String dob         = row.getCell(10).getStringCellValue();
            String gender      = row.getCell(11).getStringCellValue();
            String agree       = row.getCell(12).getStringCellValue();

            // Text Inputs
            driver.findElement(By.xpath("//input[@id='firstname']")).sendKeys(firstName);
            driver.findElement(By.xpath("//input[@id='lasttname']")).sendKeys(lastName);

            driver.findElement(By.id("email")).clear();
            driver.findElement(By.id("email")).sendKeys(email);

            driver.findElement(By.xpath("//input[@id='Phno']")).sendKeys(phone);

            driver.findElement(By.xpath("//input[@id='Addl1']")).sendKeys(address1);

            driver.findElement(By.xpath("//input[@id='Addl2']")).sendKeys(address2);

            driver.findElement(By.id("state")).sendKeys(state);

            driver.findElement(By.id("postalcode")).sendKeys(postalCode);

            // Dropdowns
            //driver.findElement(By.xpath("(//div[@class='select'])[1]")).click();
            //driver.findElement(By.xpath("//div[text()='USA (+1)'" + countryCode + "']")).click();
            //driver.findElement(By.xpath("(//option[@value='1'])[1]")).click();
            
           // new Select(driver.findElement(By.xpath("(//div[@class='select'])[2]"))).selectByVisibleText(country);

            // Date of Birth
            WebElement dobField = driver.findElement(By.id("Date"));
            dobField.sendKeys(dob);
            dobField.sendKeys(Keys.TAB);

            // Gender radio button
            if (gender.equalsIgnoreCase("Male")) driver.findElement(By.id("male")).click();
            else if (gender.equalsIgnoreCase("Female")) driver.findElement(By.id("female")).click();
            else driver.findElement(By.id("trans")).click();

            // Checkbox
            if (agree.equalsIgnoreCase("Yes")) {
                WebElement checkBox = driver.findElement(By.xpath("//input[@type='checkbox']"));
                if (!checkBox.isSelected()) checkBox.click();
            }

            // Submit form
            driver.findElement(By.xpath("//input[@type='submit']")).click();

            // Optional: print success
            System.out.println("Row " + i + " submitted successfully.");

            // Navigate back for next row
            driver.navigate().back();
        }

        workbook.close();
        driver.quit();
    }
}
