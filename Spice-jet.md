package testSuitePackage;


import java.io.File;
import java.time.Duration;
import java.util.Date;
import java.util.Iterator;
import java.util.Set;
import java.util.concurrent.TimeUnit;
import java.io.IOException;
import java.text.DateFormat;
import java.text.SimpleDateFormat;

import org.openqa.selenium.OutputType;
import org.openqa.selenium.TakesScreenshot;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.chrome.ChromeDriver;
import org.apache.commons.io.FileUtils;

import org.openqa.selenium.By;
import org.openqa.selenium.Keys;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

public class SpiceJet {
	
	public static void customclick(WebDriver driver1, WebElement Object_Web, boolean test_status) throws IOException  {
		Object_Web.click();
		
		if (test_status != true) {
			//do nothing
		}
		else
		{
			Date current_date= new Date();
			DateFormat date_format = new SimpleDateFormat("yyyy-MM-dd");
			Set<String>multiPage = driver1.getWindowHandles();
			Iterator <String>it = multiPage.iterator();
			String parentId= it.next();
			String childId =it.next();
			driver1.switchTo().window(childId);
			TakesScreenshot scrShot =((TakesScreenshot)driver1);
			File src = scrShot.getScreenshotAs(OutputType.FILE);
			File Dest = new File("D://test//screenshot"+date_format.format(current_date)+".jpg");
			FileUtils.copyFile(src, Dest);
			driver1.close();  //To Close a Browser tab. 
			driver1.switchTo().window(parentId);
			}
			
	}
	

	public static void main(String[] args) throws InterruptedException, IOException {
		// TODO Auto-generated method stub
		int wait_time=10;
		
		/*Invoke/Launch Browser*/
		System.setProperty("webdriver.chrome.driver", "C:\\Users\\wtp1krd\\Downloads\\chromedriver.exe");
		WebDriver driver = new ChromeDriver();
		System.out.println("Browser opened");
		driver.manage().window().maximize(); //to Maximize windows 
		driver.manage().deleteAllCookies();  //to Delete all cookies
				
		String baseUrl = "http://spicejet.com/";
		
	    driver.get(baseUrl);
	    
		Actions advMouse = new Actions(driver);

		 /* Implicit Wait*/
	    driver.manage().timeouts().implicitlyWait(wait_time, TimeUnit.SECONDS);
	    
	    /*Framework*/
	    WebElement loginMainpage = driver.findElement(By.xpath("//a[@id='ctl00_HyperLinkLogin']"));
	    WebElement spicecashMainpage = driver.findElement(By.xpath("//a[contains(text(),'SpiceCash/SpiceClub Members')]"));

	    /*Mouse hover*/
	    advMouse.moveToElement(loginMainpage).pause(Duration.ofSeconds(2)).moveToElement(spicecashMainpage).pause(Duration.ofSeconds(2)).perform();
	    WebElement memberLoginMainpage = driver.findElement(By.linkText("Member Login"));
	    advMouse.moveToElement(memberLoginMainpage).pause(Duration.ofSeconds(2)).click().build().perform();
	    driver.navigate().back();
	    
	    WebElement vacationMainpage = driver.findElement(By.cssSelector("a[id='highlight-vacations']"));
	    if (vacationMainpage.isDisplayed())
	    {
	    	customclick(driver, vacationMainpage, true);
	    }
	    else
	    {
	    	customclick(driver, vacationMainpage, false);
	    }
	    
	    /*Parent Child Window navigation*/
	    
	    //wait_ex.until(ExpectedConditions.elementToBeClickable(driver.findElement(By.xpath("//span[text()='SPICECASH']"))));
	    //advMouse.moveToElement(driver.findElement(By.id("wrapper")).sendKeys(Keys.chord(Keys.ALT,Keys.ARROW_LEFT))
	    WebDriverWait wait_ex = new  WebDriverWait (driver, 20);
		/* For the Spicejet website for control like dropdown static, dynamic, Radio button, Select dropdown, calendar */
	    WebElement depart_element1 = driver.findElement(By.id("ctl00_mainContent_ddl_originStation1_CTXT"));

	    wait_ex.until(ExpectedConditions.elementToBeClickable(depart_element1));
	    depart_element1.click();

	   if (depart_element1.isDisplayed()) 
    	{   			 			
    		    /*From and To Dynamic dropdown list*/
    		    depart_element1.click();
    			//element_depart.click();
    			
    			driver.findElement(By.xpath("//a[@value='CCU']")).click();
    			driver.findElement(By.xpath("(//a[@value='BKK'])[2]")).click();
    			Thread.sleep(wait_time);
    			
    			/*Checkbox for Friend and family*/
    			if (!driver.findElement(By.id("ctl00_mainContent_chk_friendsandfamily")).isSelected()) 
    			{
    				driver.findElement(By.id("ctl00_mainContent_chk_friendsandfamily")).click();
    				
    			}
    			
    			/*For Select Dropdown number of Adults*/
    			Select dropdown = new Select(driver.findElement(By.id("ctl00_mainContent_ddl_Adult")));
    			dropdown.selectByValue("2");
    			dropdown.selectByIndex(4);
    			dropdown.selectByVisibleText("8");
    			Thread.sleep(wait_time);		
    			
    			/*For radio button number Roundtrip*/
    			driver.findElement(By.cssSelector("input[id='ctl00_mainContent_rbtnl_Trip_1']")).click();
    			driver.findElement(By.cssSelector("input[id='ctl00_mainContent_rbtnl_Trip_0']")).click();
    			
    			/*To see later
    			 * int count= 	driver.findElements(By.cssSelector("input[type*='radio']")).size();
    			System.out.println(count);
    			
    			for (int i=0;i<count;i++) 
    			{
    				driver.findElements(By.cssSelector("input[type*='radio']")).get(i).click();
    				System.out.println("Radio button name: "+ driver.findElements(By.cssSelector("input[type*='radio']")).get(i).getAttribute("value"));
    				if (driver.findElement(By.id("MultiCityModelAlert")).isDisplayed()) {
    					System.out.println("Wrong ");
    					driver.findElement(By.id("MultiCityModelAlert")).click();
    				}
				}*/
    			
    			
    		    /*For Calendar control*/
    			WebElement Cal_date = driver.findElement(By.xpath("//input[@id='ctl00_mainContent_view_date1']"));
    			Cal_date.click();
    			
    		    for (int Cal_count=0; Cal_count<4; Cal_count++) {
    				driver.findElement(By.cssSelector("span[class='ui-icon ui-icon-circle-triangle-e']")).click();
    		    }
    		    driver.findElement(By.xpath("//td[@data-month='3' and @data-year='2018']//child::a[contains(@class, 'ui-state-default') and text()='8']")).click();
    		    driver.findElement(By.id("flightSearchContainer"));    		
    		    driver.findElement(By.xpath("//button[@class='ui-datepicker-trigger']")).click();
    		    driver.findElement(By.xpath("//td[@data-month='4' and @data-year='2018']//child::a[contains(@class, 'ui-state-default') and text()='8']")).click();
    	}		
	
    	/*For Close browser tab and close driver*/
		driver.close();  
	    driver.quit(); //To Close a entire browser .

	}

}