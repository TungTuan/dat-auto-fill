// index.js
const path = require('path');
const fs = require('fs');
const { Builder, By, until } = require('selenium-webdriver');
const firefox = require('selenium-webdriver/firefox');
const xlsx = require('xlsx');

(async function main() {
  // --- 1) Excel read ---
  const excelFile = path.join(__dirname, 'data1.xlsx');
  if (!fs.existsSync(excelFile)) {
    console.error('data.xlsx not found. Create it in the project root and re-run.');
    process.exit(1);
  }

  const wb = xlsx.readFile(excelFile);
  const firstSheetName = wb.SheetNames[0];
  const sheet = wb.Sheets[firstSheetName];
  const rows = xlsx.utils.sheet_to_json(sheet, { defval: '' }); // array of objects
  if (!rows.length) {
    console.error('Excel sheet is empty.');
    process.exit(1);
  }

  // Example: take the first row for a login attempt
//   const { username = '', password = '' } = rows[0];

  console.log('Read from Excel:', rows);
  // --- 2) Firefox profile path (use the path you provided) ---
  const profilePath = path.join(
    'C:', 'Users', process.env.USERNAME || '',
    'AppData', 'Roaming', 'Mozilla', 'Firefox', 'Profiles',
    'bmuqywtc.Profile 1' // <-- replace with your actual profile folder if different
  );

  if (!fs.existsSync(profilePath)) {
    console.warn('Firefox profile path does not exist:', profilePath);
    console.warn('Firefox will still attempt to start, but profile arg may fail. Check the path.');
  }

  // Build firefox options: pass the -profile arg so Firefox starts with that profile
  const options = new firefox.Options();
  // Use CLI arg -profile <path>
  options.addArguments('-profile', profilePath);

  // (Optional) if you want to see the browser, comment out headless
  // options.headless(); // DON'T call if you want to see the browser

  // --- 3) Build driver and navigate ---
  const driver = await new Builder()
    .forBrowser('firefox')
    .setFirefoxOptions(options)
    .build();

  try {
    const targetUrl = 'https://admin.tenereteam.com/#/login';
    console.log('Opening', targetUrl);
    await driver.get(targetUrl);
    await driver.sleep(5000);

    const userName = await driver.wait(
        until.elementLocated(
          By.xpath('/html/body/div[1]/div/div/div/div/div/form/fieldset/section[1]/label[2]/input')
        ),
        5000
      );
      await userName.clear();
      await userName.sendKeys('khanhwhite01@gmail.com');

    
      const passWord = await driver.wait(
        until.elementLocated(
          By.xpath('/html/body/div[1]/div/div/div/div/div/form/fieldset/section[2]/label[2]/input')
        ),
        5000
      );
      await passWord.clear();
      await passWord.sendKeys('/*!j(0oW382z');


    const button = await driver.wait(
        until.elementLocated(By.xpath('/html/body/div[1]/div/div/div/div/div/form/footer/button')),
        5000 // timeout in ms
      );
    await driver.sleep(1000);
    await button.click();
    await driver.sleep(5000);
    if (rows && rows.length > 0) {
        for (let index = 0; index < rows.length; index++) {
            const element = rows[index];
            if (element.isDone === '') {
                const searchName = await driver.wait(
                    until.elementLocated(
                      By.xpath('//*[@id="prepend"]')
                    ),
                    5000
                  );
                  await searchName.clear();
                  await driver.sleep(1000);
                  await searchName.sendKeys(element.StoreName);
                  await driver.sleep(15000);
                //   const buttonSearch = await driver.wait(
                //     until.elementLocated(By.xpath('/html/body/div[1]/div/div/div/div/div/form/footer/button')),
                //     5000 // timeout in ms
                //   );
                //   await driver.sleep(1000);
                //   await buttonSearch.click();
    
                  const buttonC = await driver.wait(
                    until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[1]/div/div/div/div[4]/table/tbody/tr/td[12]/a[2]')),
                    5000 // timeout in ms
                  );
                  await driver.sleep(1000);
                  await buttonC.click();
                  console.log('before enter code');
                  if (element.Coupon.trim() === 'code') {
                    console.log('enter code');
                    const modalXpath = '/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div';
    
                    // wait until the element is located in DOM
                    const modalElement = await driver.wait(
                    until.elementLocated(By.xpath(modalXpath)),
                    10000 // timeout in ms
                    );
    
                    // wait until it is visible on screen
                    await driver.wait(
                    until.elementIsVisible(modalElement),
                    10000
                    );
    
                    console.log('✅ Modal is visible, safe to interact now');
    
                    const couponCode = await driver.wait(
                        until.elementLocated(
                          By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[1]/div[2]/input')
                        ),
                        5000
                      );
                      await driver.executeScript("arguments[0].scrollIntoView(true);", couponCode);
    
                      console.log('enter couponCode');
                        await couponCode.clear();
                        await couponCode.sendKeys(element.Code);
                        console.log('enter couponCode done');
                        const titleCode = await driver.wait(
                            until.elementLocated(
                            By.xpath('//*[@id="inputCouponTitle"]')
                            ),
                            5000
                        );
    
                        await driver.executeScript("arguments[0].scrollIntoView(true);", couponCode);
    
                        await titleCode.clear();
                        await titleCode.sendKeys(element.Title.replace('...', element.StoreName).replace(',,,', (element.Sale * 100).toFixed(0) + "%"));
    
                        const buttonTop = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[2]/div/div[5]/div/label[1]/span')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonTop.click();
    
                          await driver.sleep(1000);
                          const xpath = `//select[@id='currency-coupon']/option[@value='${element.Mark}']`;
    
                          const option = await driver.findElement(By.xpath(xpath));
                          await option.click();
                          await driver.sleep(1000);
    
                        const buttonExclusive = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[5]/div/label[2]/span')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonExclusive.click();
    
                          const buttonVerified = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[6]/div/label[1]/span')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonVerified.click();
    
                          await driver.findElement(By.xpath("/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[7]/div/div/div[2]/span/input[2]")).sendKeys(element.Image);
                          await driver.sleep(1000);
    
                          const buttonPubish = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[3]/button[2]')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonPubish.click();
                          await driver.sleep(1000);
                        }
    
                        if (element?.Coupon === 'deal') { 
                            console.log('enter code');
                            const modalXpath = '/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div';
            
                            // wait until the element is located in DOM
                            const modalElement = await driver.wait(
                            until.elementLocated(By.xpath(modalXpath)),
                            10000 // timeout in ms
                            );
                            // wait until it is visible on screen
                            await driver.wait(
                                until.elementIsVisible(modalElement),
                                10000
                                );
                            
                            const greatOfferXpath = `//*[@id="add_coupon_type"]/option[@value='Great Offer']`;
    
                          const greatOffer = await driver.findElement(By.xpath(greatOfferXpath));
                          await greatOffer.click();
                          await driver.sleep(1000);
    
                          const titleCode = await driver.wait(
                            until.elementLocated(
                            By.xpath('//*[@id="inputCouponTitle"]')
                            ),
                            5000
                        );
                        await titleCode.clear();
                        await titleCode.sendKeys(element.Title.replace('...', element.StoreName));
    
                        const buttonTop = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[2]/div/div[5]/div/label[1]/span')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonTop.click();
    
                          await driver.sleep(1000);
                          const xpath = `//select[@id='currency-coupon']/option[@value='${element.Mark}']`;
    
                          const option = await driver.findElement(By.xpath(xpath));
                          await option.click();
                          await driver.sleep(1000);
    
                        const buttonExclusive = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[5]/div/label[2]/span')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonExclusive.click();
    
                          const buttonVerified = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[2]/form/div[6]/div/label[1]/span')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonVerified.click();
    
                          await driver.sleep(1000);
                          const buttonPubish = await driver.wait(
                            until.elementLocated(By.xpath('/html/body/div[1]/div[1]/div[3]/div[1]/div[1]/div[2]/section/div/article[2]/div[1]/div/div/div/div[1]/div/div/div[3]/button[2]')),
                            5000 // timeout in ms
                          );
                          await driver.sleep(1000);
                          await buttonPubish.click();
                          await driver.sleep(1000);
                        }
            }
           
        }
    }


  } catch (err) {
    console.error('Error during run:', err);
  } finally {
    // Uncomment to close the browser when finished:
    // await driver.quit();
    console.log('Script finished. (Browser left open for inspection; call driver.quit() to close.)');
  }
})();
