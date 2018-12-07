package testSuitePackage;

import java.util.Date;
import java.text.DateFormat;
import java.text.ParseException;
import java.text.SimpleDateFormat;
import java.util.concurrent.TimeUnit;
import org.openqa.selenium.By;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;


public class testFrame {

	public static void main(String[] args) throws ParseException {
		
		 String date_output= "23/01/2018";

		// Create object of SimpleDateFormat class and decide the format
		 DateFormat dateFormat = new SimpleDateFormat("yyyy-MM-dd");
		 
		 //get current date time with Date()
		 Date date = new Date();
		 
		 // Now format the date
		 String date1= dateFormat.format(date);
		 
		 // Print the Date
		 System.out.println(date1);
		


		/*
		 * System.setProperty("webdriver.chrome.driver", "C:\\Users\\wtp1krd\\Downloads\\chromedriver.exe");
		 
		WebDriver driver = new ChromeDriver();
		System.out.println("Browser opened");
		driver.manage().window().maximize();
		
		String baseUrl = "https://www.finvasia.com/";
	    driver.get(baseUrl);
	    
	    Thread.sleep(2000);
	    driver.switchTo().frame(driver.findElement(By.id("message-placeholder")).sendKeys("Test"));
	    
		driver.close();  
	    driver.quit();
*/
	}

}