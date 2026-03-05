package RishabhProject.DataDrivenProject;

import java.io.IOException;
import java.time.Duration;

import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.Select;



public class FDCalculator extends ExcelUtils {

	public static void main(String[] args) throws IOException {
		WebDriver driver = new ChromeDriver();
		driver.manage().window().maximize();
		driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
		driver.get("https://www.sbisecurities.in/calculators/fd-calculator");
		// Get the file path of the Excel file
		String filepath = System.getProperty("user.dir")+"\\TestData\\ROIData.xlsx";
		// Get the row count of the sheet
		int rows = ExcelUtils.getRowCount(filepath, "Sheet1");
		
		for(int r=1; r<=rows; r++) // Loop through the rows of the sheet
		{
			String principal = ExcelUtils.getCellData(filepath, "Sheet1", r, 0); // Get the cell data of a cell
			String Period = ExcelUtils.getCellData(filepath, "Sheet1", r, 1);    // Get the cell data of a cell
			String ROI = ExcelUtils.getCellData(filepath, "Sheet1", r, 2);      // Get the cell data of a cell
			String CompoundingFrequency = ExcelUtils.getCellData(filepath, "Sheet1", r, 3);  // Get the cell data of a cell
			String MaturityValue = ExcelUtils.getCellData(filepath, "Sheet1", r, 4);   // Get the cell data of a cell
			System.out.println("Principal: "+principal+" Rate: "+ROI+" Time: "+Period+""
					+ " Compounding Frequency: "+CompoundingFrequency+" Maturity Value: "+MaturityValue);
			
			driver.findElement(By.xpath("(//input[@id='input_fd_investment'])[1]")).sendKeys(principal);  // Enter the principal amount
			driver.findElement(By.xpath("(//input[@id='input_fd_investment'])[2]")).sendKeys(Period);  // Enter the time period
			driver.findElement(By.cssSelector("#input_interest")).sendKeys(ROI);  // Enter the rate of interest
			
			
			Select DrpDown = new Select(driver.findElement(By.xpath("//select[@id='frequency']")));  // Select the compounding frequency
			DrpDown.selectByVisibleText(CompoundingFrequency);  // Select the compounding frequency
			
			driver.findElement(By.cssSelector("button[type='submit']")).click(); // Click on the calculate button
			// Get the actual maturity value
			String ActualMaturityValue = driver.findElement(By.xpath("//div[@class='border']//p[1]//span")).getText(); 	
			System.out.println("Actual Maturity Value: "+ActualMaturityValue);
			// Remove the currency symbol and commas from the actual maturity value
			String Value = ActualMaturityValue.replaceAll("₹", "").replace(",", "").trim(); 
			 
			// Compare the actual maturity value with the expected maturity value and print the result
			if(Double.parseDouble(Value)==Double.parseDouble(MaturityValue))
			 {
				 System.out.println("Test Passed"); 
				 ExcelUtils.setCellData(filepath, "Sheet1", r, 6, "Passed"); 
				 ExcelUtils.fillGreenColor(filepath, "Sheet1", r, 6);
			 }
			 else
			 {
				 System.out.println("Test Failed");
				 ExcelUtils.setCellData(filepath, "Sheet1", r, 6, "Failed");
				 ExcelUtils.fillRedColor(filepath, "Sheet1", r, 6);
			 }
			 
			// Clear the input fields for the next iteration
			 driver.findElement(By.xpath("(//input[@id='input_fd_investment'])[1]")).clear();
			 driver.findElement(By.xpath("(//input[@id='input_fd_investment'])[2]")).clear();
			 driver.findElement(By.cssSelector("#input_interest")).clear();
			 
		}
		
		driver.quit();
		
	}

}