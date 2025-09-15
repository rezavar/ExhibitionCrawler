const axios = require('axios');
const cheerio = require('cheerio');
const fs = require('fs');
const XLSX = require('xlsx');

class CompanyCrawler {
    constructor() {
        this.baseUrl = 'https://talksiran.com';
        this.results = [];
        this.allCompaniesData = [];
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
     * دریافت صفحه وب و پارس کردن HTML
     */
    async fetchPage(url) {
        try {
            console.log(`در حال دریافت صفحه: ${url}`);
            const response = await axios.get(url, {
                headers: {
                    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
                },
                timeout: 10000
            });
            return cheerio.load(response.data);
        } catch (error) {
            console.error(`خطا در دریافت صفحه ${url}:`, error.message);
            return null;
        }
    }

    /**
     * استخراج اطلاعات شرکت از صفحه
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
     * نمایش اطلاعات استخراج شده
     */
    displayResults(data) {
        console.log('\n' + '='.repeat(50));
        console.log('اطلاعات شرکت استخراج شده:');
        console.log('='.repeat(50));
        
        Object.entries(data).forEach(([key, value]) => {
            if (value) {
                console.log(`${key}: ${value}`);
            }
        });
        
        console.log('='.repeat(50) + '\n');
    }

    /**
     * ذخیره همه نتایج در فایل XLSX
     */
    async saveAllToFile(filename = 'all_companies_data.xlsx') {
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
            
            console.log(`\n✅ همه نتایج (${this.allCompaniesData.length} شرکت) در فایل ${filename} ذخیره شد.`);
        } catch (error) {
            console.error('خطا در ذخیره فایل XLSX:', error.message);
        }
    }

    /**
     * کراول کردن یک صفحه خاص
     */
    async crawlSinglePage(url) {
        try {
            console.log(`🔄 در حال کراول: ${url}`);
            
            // دریافت و پارس صفحه
            const $ = await this.fetchPage(url);
            if (!$) {
                console.log(`❌ خطا در دریافت صفحه: ${url}`);
                return null;
            }

            // استخراج اطلاعات
            const companyData = this.extractCompanyData($);
            
            // بررسی اینکه آیا داده‌ای استخراج شده یا نه
            const hasData = Object.values(companyData).some(value => value && value.trim() !== '');
            
            if (hasData) {
                console.log(`✅ داده استخراج شد: ${companyData.نام_شرکت || 'نام نامشخص'}`);
                this.allCompaniesData.push(companyData);
                return companyData;
            } else {
                console.log(`⚠️ هیچ داده‌ای در این صفحه یافت نشد: ${url}`);
                return null;
            }
        } catch (error) {
            console.error(`❌ خطا در کراول ${url}:`, error.message);
            return null;
        }
    }

    /**
     * اجرای اصلی کراولر برای چندین صفحه
     */
    async crawl() {
        console.log('🚀 شروع کراولر برای چندین صفحه...\n');
        
        // خواندن تنظیمات از package.json
        const config = this.readConfigFromPackage();
        if (!config) {
            console.error('تنظیمات معتبری در package.json یافت نشد.');
            return;
        }

        const { baseUrl, endNumber } = config;

        // استخراج عدد پایانی
        const startNumber = this.extractNumberFromUrl(baseUrl);
        if (!startNumber) {
            console.error('نمی‌توان عدد پایانی آدرس را استخراج کرد.');
            return;
        }
        console.log(`📊 شروع از شماره ${startNumber} تا ${endNumber}\n`);

        let successCount = 0;
        let errorCount = 0;

        // حلقه کراول کردن
        for (let i = startNumber; i <= endNumber; i++) {
            const url = this.generateUrl(baseUrl, i);
            
            try {
                const result = await this.crawlSinglePage(url);
                if (result) {
                    successCount++;
                } else {
                    errorCount++;
                }
                
                // تاخیر کوتاه برای جلوگیری از بارگذاری بیش از حد سرور
                await new Promise(resolve => setTimeout(resolve, 1000));
                
                // نمایش پیشرفت
                if (i % 10 === 0 || i === endNumber) {
                    console.log(`📈 پیشرفت: ${i - startNumber + 1}/${endNumber - startNumber + 1} - موفق: ${successCount}, خطا: ${errorCount}\n`);
                }
                
            } catch (error) {
                console.error(`❌ خطای کلی در شماره ${i}:`, error.message);
                errorCount++;
            }
        }

        console.log(`\n🎉 کراول کردن تمام شد!`);
        console.log(`✅ صفحات موفق: ${successCount}`);
        console.log(`❌ صفحات ناموفق: ${errorCount}`);
        console.log(`📊 کل صفحات: ${endNumber - startNumber + 1}`);

        // ذخیره همه نتایج در فایل
        await this.saveAllToFile();
        
        return this.allCompaniesData;
    }
}

// منوی انتخاب کراولر
async function showMenu() {
    const readline = require('readline');
    const rl = readline.createInterface({
        input: process.stdin,
        output: process.stdout
    });

    console.log('\n=== Company Crawler Menu ===');
    console.log('1. Normal Crawler (Axios + Cheerio) - Slow but reliable');
    console.log('2. Fast Crawler (Playwright) - Fast but some timeouts');
    console.log('3. Hybrid Crawler (Axios + Playwright) - Best of both worlds');
    console.log('4. Exit');
    console.log('');

    return new Promise((resolve) => {
        rl.question('Select crawler type (1-4): ', (answer) => {
            rl.close();
            resolve(answer.trim());
        });
    });
}

// اجرای کراولر
if (require.main === module) {
    (async () => {
        const choice = await showMenu();
        
        switch(choice) {
            case '1':
                console.log('\nStarting Normal Crawler...');
                const crawler = new CompanyCrawler();
                await crawler.crawl();
                break;
                
            case '2':
                console.log('\nStarting Fast Crawler...');
                const fastCrawler = require('./fast-crawler');
                const fast = new fastCrawler();
                await fast.crawl();
                break;
                
            case '3':
                console.log('\nStarting Hybrid Crawler...');
                const hybridCrawler = require('./hybrid-crawler');
                const hybrid = new hybridCrawler();
                await hybrid.crawl();
                break;
                
            case '4':
                console.log('Goodbye!');
                process.exit(0);
                break;
                
            default:
                console.log('Invalid choice. Please run again.');
                process.exit(1);
        }
    })().catch(error => {
        console.error('Error:', error.message);
        process.exit(1);
    });
}

module.exports = CompanyCrawler;
