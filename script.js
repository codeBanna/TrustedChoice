const { Builder, By } = require('selenium-webdriver');
const chrome = require('selenium-webdriver/chrome');
const XLSX = require('xlsx');
const fs = require('fs');

const BASE_URL = 'https://www.trustedchoice.com';
const workbookFile = 'AgencyDataforIndiana.xlsx';

const IGNORED_SOCIAL_LINKS = new Set([
    'https://www.facebook.com/TrustedChoice/',
    'https://www.youtube.com/channel/UCLowU2v3SckHc_GfMzIi5mw',
    'https://www.instagram.com/trustedchoice/#',
    'https://www.linkedin.com/company/trustedchoice/',
    'https://twitter.com/Trusted_Choice'
]);

let options = new chrome.Options();
options.addArguments('--disable-gpu');
options.addArguments('--no-sandbox');
options.addArguments('--disable-dev-shm-usage');

let workbook, worksheet;

if (fs.existsSync(workbookFile)) {
    workbook = XLSX.readFile(workbookFile);
    worksheet = workbook.Sheets["Agencies"];
    if (!worksheet) {
        worksheet = XLSX.utils.json_to_sheet([]);
        XLSX.utils.book_append_sheet(workbook, worksheet, "Agencies");
    }
} else {
    worksheet = XLSX.utils.json_to_sheet([]);
    workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, worksheet, "Agencies");
}

function appendRowToSheet(row) {
    const sheetData = XLSX.utils.sheet_to_json(worksheet);
    sheetData.push(row);
    worksheet = XLSX.utils.json_to_sheet(sheetData);
    workbook.Sheets["Agencies"] = worksheet;
    XLSX.writeFile(workbook, workbookFile);
}

(async function scrapeData() {
    const driver = await new Builder()
        .forBrowser('chrome')
        .setChromeOptions(options)
        .build();

    try {
        console.log("Visiting main WA agent directory...");
        await driver.get(`${BASE_URL}/agent/in/`);
        await driver.sleep(3000);

        let cityLinks = await driver.findElements(By.xpath("//a[starts-with(@href, '/agent/in/') and string-length(@href) > 10]"));
        let cityHrefs = new Set();

        for (let link of cityLinks) {
            let href = await link.getAttribute('href');
            if (href && href !== `${BASE_URL}/agent/in/`) {
                cityHrefs.add(href);
            }
        }

        console.log(`Found ${cityHrefs.size} city links.`);

        for (let cityUrl of cityHrefs) {
            console.log(`\n🔍 Scraping city page: ${cityUrl}`);
            await driver.get(cityUrl);
            await driver.sleep(3000);

            let profileLinks = await driver.findElements(By.css('a.agency-directory-profile-button'));
            console.log(`Found ${profileLinks.length} agency profiles.`);

            let profileHrefs = [];
            for (let profileLink of profileLinks) {
                let href = await profileLink.getAttribute('href');
                if (href) {
                    profileHrefs.push(href.startsWith('http') ? href : `${BASE_URL}${href}`);
                }
            }

            for (let profileUrl of profileHrefs) {
                try {
                    console.log(`Visiting agency profile: ${profileUrl}`);
                    await driver.get(profileUrl);
                    await driver.sleep(3000);

                    let agencyName = await driver.findElement(By.css('h1')).getText();

                    let agencyAddress = '';
                    try {
                        let addressElement = await driver.findElement(By.css('address.d-block.mb-3 div.font-condensed.lh-sm'));
                        let spans = await addressElement.findElements(By.css('span'));
                        for (let span of spans) {
                            agencyAddress += await span.getText() + ' ';
                        }
                        agencyAddress = agencyAddress.trim();
                    } catch (e) {
                        console.log('Address not found');
                    }

                    let trustedChoicePhone = '';
                    try {
                        let phoneElements = await driver.findElements(By.css('#agency-profile-btn-container a[href^="tel:"] span'));
                        for (let elem of phoneElements) {
                            let phoneText = await elem.getText();
                            if (!['(855) 372-0071', '(855) 372-0075'].includes(phoneText)) {
                                trustedChoicePhone = phoneText;
                                break;
                            }
                        }
                    } catch (e) {
                        console.log('Phone number not found');
                    }

                    let websiteUrl = '';
                    try {
                        let linkElements = await driver.findElements(By.css('a[href^="http"]'));
                        for (let link of linkElements) {
                            let linkText = (await link.getText()).toLowerCase();
                            if (linkText.includes('agency website')) {
                                websiteUrl = await link.getAttribute('href');
                                break;
                            }
                        }
                    } catch (e) {
                        console.log('Website link not found');
                    }

                    // Profile Page Social Media
                    let facebook = '', linkedin = '', instagram = '', youtube = '', twitter = '';

                    try {
                        let socialLinks = await driver.findElements(By.css('a[href^="http"]'));
                        for (let link of socialLinks) {
                            let href = (await link.getAttribute('href')).trim();
                            const lowerHref = href.toLowerCase();

                            if (!href || IGNORED_SOCIAL_LINKS.has(href)) continue;
                            if (href.includes('/tr?') || href.includes('/collect?') || href.includes('/plugins/') ||
                                href.includes('sharer.php') || href.includes('widgetapi') || href.includes('iframe_api')) {
                                continue;
                            }

                            if (lowerHref.includes('facebook.com') && !facebook) facebook = href;
                            else if (lowerHref.includes('linkedin.com') && !linkedin && !href.includes('/collect')) linkedin = href;
                            else if (lowerHref.includes('instagram.com') && !instagram && !href.includes('?igshid=')) instagram = href;
                            else if (lowerHref.includes('youtube.com') && !youtube && !href.includes('/s/player/')) youtube = href;
                            else if (lowerHref.includes('twitter.com') && !twitter) twitter = href;
                        }
                    } catch (e) {
                        console.log('Error extracting social media links from profile');
                    }

                    // Website Homepage Social Media
                    let email = '';
                    let websiteFacebook = '', websiteLinkedin = '', websiteInstagram = '', websiteYoutube = '', websiteTwitter = '';

                    if (websiteUrl) {
                        try {
                            await driver.get(websiteUrl);
                            await driver.sleep(5000);

                            let pageSource = await driver.getPageSource();

                            const emailMatch = pageSource.match(/[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/);
                            email = emailMatch ? emailMatch[0] : '';

                            const allSocialMatches = [...pageSource.matchAll(/https?:\/\/[^\s"'<>]+/g)];

                            for (let match of allSocialMatches) {
                                let href = match[0].trim();
                                const lowerHref = href.toLowerCase();

                                if (!href || IGNORED_SOCIAL_LINKS.has(href)) continue;

                                const isJunk = href.includes('/tr?') || href.includes('/collect?') || href.includes('/plugins/')
                                    || href.includes('widgetapi') || href.includes('iframe_api') || href.includes('sharer.php')
                                    || href.includes('img.youtube.com') || href.includes('/s/player/') || href.includes('/static.');

                                if (isJunk) continue;

                                if (lowerHref.includes('facebook.com') && !websiteFacebook) websiteFacebook = href;
                                else if (lowerHref.includes('linkedin.com') && !websiteLinkedin && !lowerHref.includes('/collect')) websiteLinkedin = href;
                                else if (lowerHref.includes('instagram.com') && !websiteInstagram && !lowerHref.includes('?igshid=')) websiteInstagram = href;
                                else if (lowerHref.includes('youtube.com') && !websiteYoutube && !lowerHref.includes('/s/player/')) websiteYoutube = href;
                                else if (lowerHref.includes('twitter.com') && !websiteTwitter) websiteTwitter = href;
                            }
                        } catch (e) {
                            console.log(`Error visiting website homepage: ${websiteUrl}`);
                        }
                    }

                    appendRowToSheet({
                        agencyName,
                        agencyAddress,
                        trustedChoicePhone,
                        websiteUrl,
                        email,
                        linkedin,
                        facebook,
                        instagram,
                        youtube,
                        twitter,
                        websiteFacebook,
                        websiteLinkedin,
                        websiteInstagram,
                        websiteYoutube,
                        websiteTwitter
                    });

                    console.log(`✅ Saved: ${agencyName}`);
                    await driver.get(cityUrl);
                    await driver.sleep(3000);

                } catch (err) {
                    console.log('⚠️ Skipping profile due to error:', err.message);
                }
            }
        }

        console.log(`\n✅ Scraping complete. Data saved to ${workbookFile}`);

    } catch (err) {
        console.error("❌ Unexpected error:", err);
    } finally {
        await driver.quit();
    }
})();
