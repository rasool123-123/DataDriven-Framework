package Excel.com;

import java.io.IOException;
import java.time.Duration;

import org.openqa.selenium.By;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

public class FDCalculator {
	public static void main(String[]args) throws IOException, InterruptedException {
		ChromeDriver driver = new ChromeDriver();
		WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(10));

	

		//driver.manage().timeouts().implicitlyWait(Duration.ofSeconds(10));
		driver.get("https://www.sbisecurities.in/calculators/fd-calculator");
		driver.manage().window().maximize();
		String filepath = System.getProperty("user.dir")+"\\exceldata\\fd.xlsx";
		int rows = ExcelUtilityClass.getRowCount(filepath, "sheet1");
		
		
		for(int i=1;i<=rows;i++) {
		//	read data from excel
			String fd =  ExcelUtilityClass.getCellData(filepath, "sheet1",  i,0);
			//int fd = Integer.parseInt(fd1);
			
			String period =  ExcelUtilityClass.getCellData(filepath, "sheet1",  i,1);
			String intrst =  ExcelUtilityClass.getCellData(filepath, "sheet1",  i,2);
			String freq=  ExcelUtilityClass.getCellData(filepath, "sheet1",  i,3);	
			String expected_mv =  ExcelUtilityClass.getCellData(filepath, "sheet1",  i,4);
			
			//pass above data into application
			
			
			
			driver.findElement(By.xpath("//div[@class='input-group']//input[@id='input_fd_investment']")).sendKeys(fd);
			System.out.println(fd);
			
			driver.findElement(By.xpath("//input[@name='years']")).sendKeys(period);
			System.out.println(period);
			
;
			driver.findElement(By.xpath("//input[@id='input_interest']")).sendKeys(intrst);
			System.out.println(intrst);
			Select sel = new Select(driver.findElement(By.xpath("//select[@id='frequency']")));
			sel.selectByVisibleText(freq);
			System.out.println(freq);
			WebElement submitBtn = wait.until(
				    ExpectedConditions.elementToBeClickable(
				        By.xpath("//button[normalize-space()='Calculate']")
				    )
				);

				submitBtn.click();
			//driver.findElement(By.xpath("/html[1]/body[1]/app-root[1]/app-fd-calculator[1]/div[1]/div[1]/div[1]/div[1]/div[1]/form[1]/div[3]/div[1]/button[1]")).click();
			//Thread.sleep(3000);
			/*String Actual_mv = driver.findElement(By.xpath("div[class='container'] p:nth-child(1) span:nth-child(1)")).getText();
			System.out.println(Actual_mv);
			if(Double.parseDouble(Actual_mv)==Double.parseDouble(expected_mv)) {
				System.out.println("Test Passed");
				ExcelUtilityClass.setCellData(filepath, "sheet1",i,5,"passed");
			}
			else {
				System.out.println("Test failed");
				ExcelUtilityClass.setCellData(filepath, "sheet1",i,5,"failed");
				
			}*/
			
		}
		driver.quit();
	}

}
