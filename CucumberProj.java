package org.test;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.IOException;
import java.time.Duration;
import java.util.HashMap;
import java.util.Map;
import java.util.concurrent.TimeUnit;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.Alert;
import org.openqa.selenium.By;
import org.openqa.selenium.JavascriptExecutor;
import org.openqa.selenium.Keys;
import org.openqa.selenium.WebDriver;
import org.openqa.selenium.WebElement;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.chrome.ChromeOptions;
import org.openqa.selenium.interactions.Actions;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.Select;
import org.openqa.selenium.support.ui.WebDriverWait;

import io.github.bonigarcia.wdm.WebDriverManager;

public class CucumberProj {

public static void main(String[] args) throws InterruptedException, IOException {
// TODO Auto-generated method stub

File f = new File("C:\\Users\\DELL\\eclipse-workspace\\SAmpleMaven\\src\\test\\resources\\Data\\testdatafile.xlsx");
FileInputStream fin = new FileInputStream(f);
Workbook w = new XSSFWorkbook(fin);
Sheet s = w.getSheet("TestData");
// Row r = s.getRow(2);
// Cell c = r.getCell(0);
// System.out.println(c);

for(int i=0; i<s.getPhysicalNumberOfRows(); i++) {
Row r = s.getRow(i);
for(int j=0; j<r.getPhysicalNumberOfCells(); j++) {
Cell c = r.getCell(j);
System.out.println(c);
}
}

WebDriverManager.chromedriver().setup();

ChromeOptions options = new ChromeOptions();
        options.addArguments("disable-save-password-bubble"); // Disable save password prompt
        options.addArguments("disable-infobars"); // Disable info bars like "Chrome is being controlled"
        options.addArguments("profile.password_manager_enabled=false"); // Disable the password manager
        options.addArguments("credentials_enable_service=false"); // Disable credentials service
        options.addArguments("--disable-save-password-bubble");
        options.addArguments("--disable-autofill");
        options.addArguments("--disable-notifications");
        Map<String, Object> prefs = new HashMap<String, Object>();
        prefs.put("credentials_enable_service", false);
        prefs.put("profile.password_manager_enabled", false);
        options.setExperimentalOption("prefs", prefs);

        // Initialize WebDriver with the ChromeOptions
        //WebDriver driver = new ChromeDriver(options);

WebDriver d = new ChromeDriver(options);
d.manage().window().maximize();
d.get("https://demo.opencart.com/");
Thread.sleep(10000);
d.manage().timeouts().implicitlyWait(Duration.ofSeconds(600));

WebElement search = d.findElement(By.xpath("//input[@name='search']"));
search.sendKeys("ipod");
Thread.sleep(5000);
//d.manage().timeouts().implicitlyWait(Duration.ofSeconds(5));

WebElement magnify = d.findElement(By.xpath("//button[@class='btn btn-light btn-lg']"));
magnify.click();
d.manage().timeouts().implicitlyWait(Duration.ofSeconds(5));

// WebElement prodcomp = d.findElement(By.xpath("//a[contains(@id,'compare-total')]"));
// WebDriverWait wait = new WebDriverWait(d, Duration.ofSeconds(2));
// wait.until(ExpectedConditions.visibilityOf(prodcomp));

JavascriptExecutor js = (JavascriptExecutor) d;
js.executeScript("window.scrollBy(0,750)", "");
Thread.sleep(2000);

// WebElement addtoCart1 = d.findElement(By.xpath("(//i[@class='fa-solid fa-shopping-cart'])"));
// addtoCart1.click();
// Thread.sleep(2000);

// for (int j=1; j<5; j++) {
// WebElement addtoCart = d.findElement(By.xpath("//*[@id=\"product-list\"]/div[j]/div/div[2]/form/div/button[1]/i]"));
// addtoCart.click();
// Thread.sleep(2000);
// }

WebElement addtoCart2 = d.findElement(By.xpath("(//i[@class='fa-solid fa-shopping-cart'])"));
addtoCart2.click();
Thread.sleep(2000);

JavascriptExecutor js1 = (JavascriptExecutor) d;
js1.executeScript("window.scrollBy(0,-750)", "");
Thread.sleep(2000);

// WebElement itemcart = d.findElement(By.xpath("//*[@id=\"header-cart\"]/div/button/i"));
// itemcart.click();

WebElement search1 = d.findElement(By.xpath("//input[@name='search']"));
search1.clear();
search1.sendKeys("ipod nano");
Thread.sleep(5000);

WebElement magnify1 = d.findElement(By.xpath("//button[@class='btn btn-light btn-lg']"));
magnify1.click();
d.manage().timeouts().implicitlyWait(Duration.ofSeconds(5));

JavascriptExecutor js2 = (JavascriptExecutor) d;
js2.executeScript("window.scrollBy(0,750)", "");
Thread.sleep(4000);

WebElement addtoCart3 = d.findElement(By.xpath("(//i[@class='fa-solid fa-shopping-cart'])"));
addtoCart3.click();
Thread.sleep(2000);

JavascriptExecutor js4 = (JavascriptExecutor) d;
js4.executeScript("window.scrollBy(0,-750)", "");
Thread.sleep(4000);

////*[@id="header-cart"]/div/button/i
///html/body/header/div/div/div[3]/div/button/i
////*[@id="top"]/div/div[2]/ul/li[4]/a/i
////*[@id="top"]/div/div[2]/ul/li[4]/a/i
///html/body/nav/div/div[2]/ul/li[4]/a/i
////*[@id="top"]/div/div[2]/ul/li[4]/a

//fa-solid fa-cart-shopping

//WebElement opencart = d.findElement(By.xpath("(//i[@class='fa-solid fa-cart-shopping'])"));
WebElement opencart = d.findElement(By.xpath("(//*[@id=\"top\"]/div/div[2]/ul/li[4]/a/i)"));
opencart.click();
Thread.sleep(2000);

JavascriptExecutor js5 = (JavascriptExecutor) d;
js5.executeScript("window.scrollBy(0,750)", "");
Thread.sleep(4000);

WebElement estdetails = d.findElement(By.xpath("//button[@type='button' and @class='accordion-button collapsed']"));
estdetails.click();
Thread.sleep(2000);

WebElement country = d.findElement(By.id("input-country"));
Select objselect = new Select(country);
objselect.selectByVisibleText("India");
Thread.sleep(2000);

WebElement zone = d.findElement(By.id("input-zone"));
Select objselectzone = new Select(zone);
objselectzone.selectByVisibleText("Tamil Nadu");
Thread.sleep(2000);

WebElement code = d.findElement(By.id("input-postcode"));
code.sendKeys("123456");
Thread.sleep(2000);

WebElement quotes = d.findElement(By.id("button-quote"));
quotes.click();
Thread.sleep(2000);

WebElement quotesval = d.findElement(By.xpath("//input[@type='radio' and @name='shipping_method']"));
quotesval.click();
Thread.sleep(2000);

WebElement appship = d.findElement(By.id("button-shipping-method"));
appship.click();
Thread.sleep(2000);

WebElement checkout = d.findElement(By.xpath("//a[@class='btn btn-primary']"));
checkout.click();
Thread.sleep(2000);

JavascriptExecutor js6 = (JavascriptExecutor) d;
js6.executeScript("window.scrollBy(0,150)", "");
Thread.sleep(2000);

WebElement fname = d.findElement(By.id("input-firstname"));

Actions actionsfname = new Actions(d);
actionsfname.moveToElement(fname).click().keyDown(Keys.SHIFT).sendKeys("Indianaqab").keyUp(Keys.SHIFT).build().perform();

fname.sendKeys(Keys.TAB);
WebElement lname = d.findElement(By.id("input-lastname"));
lname.sendKeys("Austrianaqab");

lname.sendKeys(Keys.TAB);
WebElement email = d.findElement(By.id("input-email"));
email.sendKeys("indianaqa12.austrianaqa12@test.com");

email.sendKeys(Keys.TAB);
WebElement cmpy = d.findElement(By.id("input-shipping-company"));
cmpy.sendKeys("ABC Tech");

cmpy.sendKeys(Keys.TAB);
WebElement addr1 = d.findElement(By.id("input-shipping-address-1"));
addr1.sendKeys("123, Orange street");

addr1.sendKeys(Keys.TAB);
WebElement addr2 = d.findElement(By.id("input-shipping-address-2"));
addr2.sendKeys("Fruit avenue");

addr2.sendKeys(Keys.TAB);
WebElement shipcity = d.findElement(By.id("input-shipping-city"));
shipcity.sendKeys("Apple");

WebElement pwd = d.findElement(By.id("input-password"));
pwd.sendKeys("Zxcvb@123");

JavascriptExecutor js7 = (JavascriptExecutor) d;
js7.executeScript("window.scrollBy(0,450)", "");
Thread.sleep(2000);

WebElement subscr = d.findElement(By.xpath("//input[@type='checkbox' and @id='input-newsletter']"));
subscr.click();
Thread.sleep(1000);

WebElement read = d.findElement(By.xpath("//input[@type='checkbox' and @id='input-register-agree']"));
read.click();
Thread.sleep(2000);

JavascriptExecutor js8 = (JavascriptExecutor) d;
js8.executeScript("window.scrollBy(0,150)", "");
Thread.sleep(2000);

WebElement contn = d.findElement(By.xpath("//button[@type='submit' and @id='button-register']"));
contn.click();
Thread.sleep(2000);


JavascriptExecutor js9 = (JavascriptExecutor) d;
js9.executeScript("window.scrollBy(0,-750)", "");
Thread.sleep(2000);

// Alert alert = d.switchTo().alert();
// alert.dismiss();
// Thread.sleep(1000);

//a[contains(@href,'demo.opencart.com')]

WebElement loginpage = d.findElement(By.xpath("//*[contains(text(),'login page')]"));
loginpage.click();
Thread.sleep(5000);

WebElement emaillog = d.findElement(By.id("input-email"));
emaillog.sendKeys("indianaqa12.austrianaqa12@test.com");

WebElement pwdlog = d.findElement(By.id("input-password"));
pwdlog.sendKeys("Zxcvb@123");

JavascriptExecutor js10 = (JavascriptExecutor) d;
js10.executeScript("window.scrollBy(0,350)", "");
Thread.sleep(2000);

WebElement login = d.findElement(By.xpath("//*[contains(@type,'submit') and contains(@class, 'btn') and contains(@class, 'btn-primary')]"));
login.click();
Thread.sleep(2000);

WebElement dropdown = d.findElement(By.id("input-shipping-address"));
Select objselectdrop = new Select(dropdown);
objselectdrop.selectByIndex(1);
Thread.sleep(2000);


WebElement shipping = d.findElement(By.xpath("//button[@type='button' and @id='button-shipping-methods']"));
shipping.click();
Thread.sleep(1000);

WebElement selfltrt = d.findElement(By.xpath("//input[@type='radio' and @id='input-shipping-method-flat-flat']"));
selfltrt.click();
Thread.sleep(1000);

WebElement shippingcntn = d.findElement(By.xpath("//button[@type='submit' and @id='button-shipping-method']"));
shippingcntn.click();
Thread.sleep(1000);

WebElement pytmthd = d.findElement(By.xpath("//button[@type='button' and @id='button-payment-methods']"));
pytmthd.click();
Thread.sleep(1000);

WebElement cashon = d.findElement(By.xpath("//input[@type='radio' and @name='payment_method']"));
cashon.click();
Thread.sleep(1000);

WebElement pytmthdcntn = d.findElement(By.xpath("//button[@type='submit' and @id='button-payment-method']"));
pytmthdcntn.click();
Thread.sleep(1000);

JavascriptExecutor js11 = (JavascriptExecutor) d;
js11.executeScript("window.scrollBy(0,550)", "");
Thread.sleep(2000);

WebElement cnfrmord = d.findElement(By.xpath("//button[@type='button' and @id='button-confirm']"));
cnfrmord.click();
Thread.sleep(1000);

WebElement myacc = d.findElement(By.xpath("//*[contains(text(),'my account')]"));
myacc.click();
Thread.sleep(3000);

WebElement history = d.findElement(By.xpath("//*[contains(text(),'View your order history')]"));
history.click();
Thread.sleep(3000);

/*JavascriptExecutor js12 = (JavascriptExecutor) d;
js12.executeScript("window.scrollBy(0,350)", "");
Thread.sleep(2000);

WebElement logout = d.findElement(By.xpath("//a[@href='https://demo.opencart.com/en-gb?route=account/logout']"));
logout.click();
Thread.sleep(1000);*/

d.quit();

}

}
