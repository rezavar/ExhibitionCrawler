const axios = require('axios');
const cheerio = require('cheerio');
const { chromium } = require('playwright');
const fs = require('fs');
const XLSX = require('xlsx');

class HybridCompanyCrawler {
    constructor() {
        this.baseUrl = 'https://talksiran.com';
        this.allCompaniesData = [];
        this.browser = null;
        this.context = null;
    }

    /**
     * خواندن تنظیمات از package.json
     */
    readConfigFromPackage() {
        try {
            const packageJson = JSON.parse(fs.readFileSync('package.json', 'utf8'));
            return {
                baseUrl: packageJson.config.baseUrl,
                endNumber: packageJson.config.endNumber
            };
        } catch (error) {
            console.error('خطا در خواندن package.json:', error.message);
            return null;
        }
    }

    /**
     * استخراج عدد پایانی از آدرس
     */
    extractNumberFromUrl(url) {
        const match = url.match(/(\d+)$/);
        return match ? parseInt(match[1]) : null;
    }

    /**
     * تولید آدرس جدید با عدد جدید
     */
    generateUrl(baseUrl, number) {
        return baseUrl.replace(/\d+$/, number.toString());
    }

    /**
     * راه‌اندازی مرورگر
     */
    async setupBrowser() {
        console.log('Setting up browser...');
        this.browser = await chromium.launch({
            headless: true,
            args: [
                '--no-sandbox',
                '--disable-setuid-sandbox',
                '--disable-dev-shm-usage',
                '--disable-accelerated-2d-canvas',
                '--no-first-run',
                '--no-zygote',
                '--disable-gpu'
            ]
        });

        this.context = await this.browser.newContext({
            userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36',
            viewport: { width: 1280, height: 720 }
        });
    }

    /**
     * بستن مرورگر
     */
    async closeBrowser() {
        if (this.context) {
            await this.context.close();
        }
        if (this.browser) {
            await this.browser.close();
        }
    }

    /**
     * کراول کردن با Axios (سریع‌تر)
     */
    async crawlWithAxios(url) {
        try {
            const response = await axios.get(url, {
                headers: {
                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
                },
                timeout: 8000
            });
            
            const $ = cheerio.load(response.data);
            return this.extractCompanyData($);
        } catch (error) {
            return null;
        }
    }

    /**
     * کراول کردن با Playwright (قابل اعتمادتر)
     */
    async crawlWithPlaywright(url) {
        const page = await this.context.newPage();
        
        try {
            page.setDefaultTimeout(15000);
            
            await page.goto(url, { 
                waitUntil: 'domcontentloaded',
                timeout: 15000 
            });

            const companyData = await page.evaluate(() => {
                const data = {
                    نام_شرکت: '',
                    زمینه_فعالیت: '',
                    توضیحات_فعالیت: '',
                    وب_سایت: '',
                    مدیرعامل: '',
                    سالن: '',
                    غرفه: ''
                };

                try {
                    // استخراج نام شرکت
                    const companyNameElements = Array.from(document.querySelectorAll('p'));
                    const companyNameElement = companyNameElements.find(p => p.textContent.includes('نام شرکت'));
                    if (companyNameElement && companyNameElement.nextElementSibling) {
                        data.نام_شرکت = companyNameElement.nextElementSibling.textContent?.trim() || '';
                    }

                    // استخراج زمینه فعالیت
                    const activityFieldElements = Array.from(document.querySelectorAll('p'));
                    const activityFieldElement = activityFieldElements.find(p => p.textContent.includes('زمینه فعالیت'));
                    if (activityFieldElement && activityFieldElement.nextElementSibling) {
                        data.زمینه_فعالیت = activityFieldElement.nextElementSibling.textContent?.trim() || '';
                    }

                    // استخراج مدیرعامل
                    const ceoElements = Array.from(document.querySelectorAll('p'));
                    const ceoElement = ceoElements.find(p => p.textContent.includes('مدیرعامل'));
                    if (ceoElement && ceoElement.nextElementSibling) {
                        data.مدیرعامل = ceoElement.nextElementSibling.textContent?.trim() || '';
                    }

                    // استخراج وب‌سایت
                    const websiteElements = Array.from(document.querySelectorAll('p'));
                    const websiteElement = websiteElements.find(p => p.textContent.includes('وب‌سایت'));
                    if (websiteElement && websiteElement.nextElementSibling) {
                        const nextElement = websiteElement.nextElementSibling;
                        data.وب_سایت = nextElement.href || nextElement.textContent?.trim() || '';
                    }

                    // استخراج توضیحات فعالیت
                    const activityDescElement = document.querySelector('.prose');
                    if (activityDescElement) {
                        data.توضیحات_فعالیت = activityDescElement.textContent?.trim() || '';
                    }

                    // استخراج سالن
                    const hallElements = Array.from(document.querySelectorAll('p'));
                    const hallElement = hallElements.find(p => p.textContent.includes('سالن:'));
                    if (hallElement) {
                        const hallText = hallElement.textContent || '';
                        const hallMatch = hallText.match(/سالن:\s*(.+)/);
                        if (hallMatch) {
                            data.سالن = hallMatch[1].trim();
                        }
                    }

                    // استخراج غرفه
                    const boothElements = Array.from(document.querySelectorAll('p'));
                    const boothElement = boothElements.find(p => p.textContent.includes('غرفه:'));
                    if (boothElement) {
                        const boothText = boothElement.textContent || '';
                        const boothMatch = boothText.match(/غرفه:\s*(.+)/);
                        if (boothMatch) {
                            data.غرفه = boothMatch[1].trim();
                        }
                    }

                } catch (error) {
                    console.error('خطا در استخراج داده‌ها:', error);
                }

                return data;
            });

            await page.close();
            return companyData;

        } catch (error) {
            await page.close();
            return null;
        }
    }

    /**
     * استخراج اطلاعات شرکت از صفحه (برای Axios)
     */
    extractCompanyData($) {
        const companyData = {
            نام_شرکت: '',
            زمینه_فعالیت: '',
            توضیحات_فعالیت: '',
            وب_سایت: '',
            مدیرعامل: '',
            سالن: '',
            غرفه: ''
        };

        try {
            // استخراج نام شرکت
            const companyNameElement = $('p:contains("نام شرکت")').next('p');
            if (companyNameElement.length) {
                companyData.نام_شرکت = companyNameElement.text().trim();
            }

            // استخراج زمینه فعالیت
            const activityFieldElement = $('p:contains("زمینه فعالیت")').next('p');
            if (activityFieldElement.length) {
                companyData.زمینه_فعالیت = activityFieldElement.text().trim();
            }

            // استخراج مدیرعامل
            const ceoElement = $('p:contains("مدیرعامل")').next('p');
            if (ceoElement.length) {
                companyData.مدیرعامل = ceoElement.text().trim();
            }

            // استخراج وب‌سایت
            const websiteElement = $('p:contains("وب‌سایت")').next('a');
            if (websiteElement.length) {
                companyData.وب_سایت = websiteElement.attr('href') || websiteElement.text().trim();
            }

            // استخراج توضیحات فعالیت
            const activityDescElement = $('.prose').first();
            if (activityDescElement.length) {
                companyData.توضیحات_فعالیت = activityDescElement.text().trim();
            }

            // استخراج سالن
            const hallElement = $('p:contains("سالن:")');
            if (hallElement.length) {
                const hallText = hallElement.text();
                const hallMatch = hallText.match(/سالن:\s*(.+)/);
                if (hallMatch) {
                    companyData.سالن = hallMatch[1].trim();
                }
            }

            // استخراج غرفه
            const boothElement = $('p:contains("غرفه:")');
            if (boothElement.length) {
                const boothText = boothElement.text();
                const boothMatch = boothText.match(/غرفه:\s*(.+)/);
                if (boothMatch) {
                    companyData.غرفه = boothMatch[1].trim();
                }
            }

        } catch (error) {
            console.error('خطا در استخراج داده‌ها:', error.message);
        }

        return companyData;
    }

    /**
     * کراول کردن یک صفحه با روش ترکیبی
     */
    async crawlSinglePage(url) {
        // ابتدا با Axios تلاش می‌کنیم (سریع‌تر)
        let companyData = await this.crawlWithAxios(url);
        
        if (companyData) {
            const hasData = Object.values(companyData).some(value => value && value.trim() !== '');
            if (hasData) {
                return companyData;
            }
        }
        
        // اگر Axios موفق نبود، با Playwright تلاش می‌کنیم
        companyData = await this.crawlWithPlaywright(url);
        
        if (companyData) {
            const hasData = Object.values(companyData).some(value => value && value.trim() !== '');
            if (hasData) {
                return companyData;
            }
        }
        
        return null;
    }

    /**
     * کراول کردن موازی چندین صفحه
     */
    async crawlPagesParallel(urls, concurrency = 6) {
        const results = [];
        
        for (let i = 0; i < urls.length; i += concurrency) {
            const batch = urls.slice(i, i + concurrency);
            
            const batchPromises = batch.map(url => this.crawlSinglePage(url));
            const batchResults = await Promise.allSettled(batchPromises);
            
            batchResults.forEach((result, index) => {
                if (result.status === 'fulfilled' && result.value) {
                    this.allCompaniesData.push(result.value);
                    results.push(result.value);
                }
            });
            
            // تاخیر کوتاه بین دسته‌ها
            if (i + concurrency < urls.length) {
                await new Promise(resolve => setTimeout(resolve, 1000));
            }
            
            // نمایش درصد پیشرفت
            const progress = Math.min(i + concurrency, urls.length);
            const percentage = Math.round((progress / urls.length) * 100);
            process.stdout.write(`\rProgress: ${percentage}% (${progress}/${urls.length}) - Success: ${this.allCompaniesData.length}`);
        }
        
        console.log(''); // خط جدید
        return results;
    }

    /**
     * ذخیره همه نتایج در فایل XLSX
     */
    async saveAllToFile(filename = 'hybrid_companies_data.xlsx') {
        try {
            if (this.allCompaniesData.length === 0) {
                console.log('هیچ داده‌ای برای ذخیره وجود ندارد.');
                return;
            }

            // تبدیل داده‌ها به فرمت مناسب برای Excel
            const excelData = this.allCompaniesData.map(data => ({
                'نام شرکت': data.نام_شرکت,
                'زمینه فعالیت': data.زمینه_فعالیت,
                'توضیحات فعالیت': data.توضیحات_فعالیت,
                'وب‌سایت': data.وب_سایت,
                'مدیرعامل': data.مدیرعامل,
                'سالن': data.سالن,
                'غرفه': data.غرفه
            }));

            // ایجاد workbook جدید
            const workbook = XLSX.utils.book_new();
            
            // تبدیل داده‌ها به worksheet
            const worksheet = XLSX.utils.json_to_sheet(excelData);
            
            // تنظیم عرض ستون‌ها
            const columnWidths = [
                { wch: 30 }, // نام شرکت
                { wch: 20 }, // زمینه فعالیت
                { wch: 40 }, // توضیحات فعالیت
                { wch: 25 }, // وب‌سایت
                { wch: 25 }, // مدیرعامل
                { wch: 20 }, // سالن
                { wch: 15 }  // غرفه
            ];
            worksheet['!cols'] = columnWidths;

            // اضافه کردن worksheet به workbook
            XLSX.utils.book_append_sheet(workbook, worksheet, 'اطلاعات شرکت‌ها');
            
            // نوشتن فایل
            XLSX.writeFile(workbook, filename);
            
            console.log(`\nResults saved: ${this.allCompaniesData.length} companies in ${filename}`);
        } catch (error) {
            console.error('خطا در ذخیره فایل XLSX:', error.message);
        }
    }

    /**
     * اجرای اصلی کراولر ترکیبی
     */
    async crawl() {
        const startTime = Date.now();
        
        console.log('Starting Hybrid Crawler (Axios + Playwright)...');
        
        // خواندن تنظیمات از package.json
        const config = this.readConfigFromPackage();
        if (!config) {
            console.error('Invalid config in package.json');
            return;
        }

        const { baseUrl, endNumber } = config;

        // استخراج عدد پایانی
        const startNumber = this.extractNumberFromUrl(baseUrl);
        if (!startNumber) {
            console.error('Cannot extract number from URL');
            return;
        }
        console.log(`Range: ${startNumber} to ${endNumber}`);

        // راه‌اندازی مرورگر
        await this.setupBrowser();

        try {
            // تولید لیست آدرس‌ها
            const urls = [];
            for (let i = startNumber; i <= endNumber; i++) {
                urls.push(this.generateUrl(baseUrl, i));
            }

            // کراول کردن موازی
            await this.crawlPagesParallel(urls, 6); // 6 صفحه همزمان

            const endTime = Date.now();
            const duration = (endTime - startTime) / 1000;

            console.log(`\nCrawling completed!`);
            console.log(`Success: ${this.allCompaniesData.length}`);
            console.log(`Failed: ${endNumber - startNumber + 1 - this.allCompaniesData.length}`);
            console.log(`Total: ${endNumber - startNumber + 1}`);
            console.log(`Time: ${duration.toFixed(2)} seconds`);
            console.log(`Speed: ${(this.allCompaniesData.length / duration).toFixed(2)} companies/second`);

            // ذخیره همه نتایج در فایل
            await this.saveAllToFile();
            
            return this.allCompaniesData;

        } finally {
            // بستن مرورگر
            await this.closeBrowser();
        }
    }
}

// اجرای کراولر
if (require.main === module) {
    const crawler = new HybridCompanyCrawler();
    crawler.crawl().catch(error => {
        console.error('خطای کلی در اجرای کراولر:', error.message);
    });
}

module.exports = HybridCompanyCrawler;
