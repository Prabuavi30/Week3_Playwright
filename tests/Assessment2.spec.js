import {test,expect} from '@playwright/test'
import exceljs from 'exceljs'

test('Assessment 2',async({page})=>{
    await page.goto('https://www.flipkart.com/');
    await  page.locator(`//div[text()='Home']`).click();
    await page.locator(`//div[@class="OfydJ4 "]/descendant::img[@src='https://rukminim2.flixcart.com/fk-p-flap/380/540/image/0a4cb0c0d40a1190.jpg?q=90']`).click();
    await page.locator('//div[@class="ybaCDx"]').first().click();
    await page.getByText('Price -- Low to High').click()
    
    let [page2]=await Promise.all([page.waitForEvent('popup'),page.locator('//div[@class="lWX0_T"]').nth(5).click()]);
    let product_title=await page2.locator('h1').first().innerText();
    let product_price=await page2.locator('//div[@class="_1psv1zeb9 _1psv1ze0"]/descendant::div[@class="css-g5y9jx"]').nth(6).innerText();

    let book=new exceljs.Workbook();
    await book.xlsx.readFile('C:/Users/ASUS/Desktop/Playwright/tests/excel.xlsx');
    let sheet=book.getWorksheet('Sheet1');
    let product_attributes = ['product_title','product_price'];
    let product_value = [product_title,product_price];
    for(let row=1;row<=2;row++){
        for(let col=1;col<=2;col++){
             sheet.getRow(row).getCell(col).value=product_attributes[row-1];
             col++;
             sheet.getRow(row).getCell(col).value=product_value[row-1];
        }
    }
    await book.xlsx.writeFile('C:/Users/ASUS/Desktop/Playwright/tests/excel.xlsx');

})