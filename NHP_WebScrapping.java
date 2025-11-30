package NHP_vendor_website;


import org.apache.poi.ss.usermodel.*;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.openqa.selenium.*;
import org.openqa.selenium.chrome.ChromeDriver;
import org.openqa.selenium.support.ui.ExpectedConditions;
import org.openqa.selenium.support.ui.WebDriverWait;

import javax.imageio.ImageIO;
import java.awt.image.BufferedImage;
import java.io.*;
import java.net.URL;
import java.nio.file.*;
import java.time.Duration;
import java.util.*;

public class NHP_WebScrapping {

// REMOVED the hardcoded EXCEL_PATH and BASE_IMAGE_FOLDER here

private static final int MIN_WIDTH = 300;
private static final int MIN_HEIGHT = 300;

public static void main(String[] args) {

    // NEW — Get both paths from user
    Scanner sc = new Scanner(System.in);

    System.out.println("Enter Excel file path:");
    String EXCEL_PATH = sc.nextLine();

    System.out.println("Enter output folder path:");
    String BASE_IMAGE_FOLDER = sc.nextLine();

    try { Files.createDirectories(Paths.get(BASE_IMAGE_FOLDER)); } 
    catch (IOException e) { e.printStackTrace(); return; }

    WebDriver driver = new ChromeDriver();
    driver.manage().window().maximize();

    FileInputStream fis = null;
    Workbook workbook = null;

    boolean popupClosed = false;
    int totalSuccess = 0;
    int totalPartial = 0;
    int totalFailed = 0;

    try {
        fis = new FileInputStream(EXCEL_PATH);
        workbook = new XSSFWorkbook(fis);
        Sheet sheet = workbook.getSheetAt(0);

        boolean skipHeader = true;

        for (Row row : sheet) {
            if (skipHeader) { skipHeader = false; continue; }

            Cell vpnCell = row.getCell(0, Row.MissingCellPolicy.RETURN_BLANK_AS_NULL);
            if (vpnCell == null) continue;
            String vpn = vpnCell.getStringCellValue().trim();
            if (vpn.isEmpty()) continue;

            Cell datasheetCell = row.getCell(1, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);
            Cell statusCell = row.getCell(2, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK);

            System.out.println("Processing VPN: " + vpn);

            Path vpnFolder = Paths.get(BASE_IMAGE_FOLDER, sanitizeFilename(vpn));
            if (Files.exists(vpnFolder)) {
                boolean hasFiles = Files.list(vpnFolder).findAny().isPresent();
                if (hasFiles) {
                    System.out.println("Images: 0 | PDFs: 0");
                    System.out.println("Status: Already Downloaded");
                    System.out.println("----------------------------------------------------");
                    datasheetCell.setCellValue("Already Downloaded");
                    statusCell.setCellValue("Already Downloaded");
                    continue;
                }
            }

            Files.createDirectories(vpnFolder);

            try {
                driver.get("https://www.nhp.com.au/");
                WebDriverWait wait = new WebDriverWait(driver, Duration.ofSeconds(20));

                // Close popups / cookie once
                if (!popupClosed) {
                    try {
                        WebElement closeBtn = wait.until(ExpectedConditions.elementToBeClickable(
                                By.xpath("//div[@class='pers-modal__btn-close-icon']")));
                        clickWithRetry(driver, closeBtn);
                    } catch (Exception ignored) {}
                    try {
                        WebElement confirm = wait.until(ExpectedConditions.elementToBeClickable(
                                By.xpath("//a[contains(text(),'Confirm')]")));
                        clickWithRetry(driver, confirm);
                    } catch (Exception ignored) {}
                    popupClosed = true;
                }

                Thread.sleep(800);

                WebElement searchBox;
                try {
                    searchBox = wait.until(ExpectedConditions.elementToBeClickable(By.name("searchTerm")));
                } catch (Exception e) {
                    driver.navigate().refresh();
                    searchBox = wait.until(ExpectedConditions.elementToBeClickable(By.name("searchTerm")));
                }

                searchBox.clear();
                searchBox.sendKeys(vpn);

                try {
                    WebElement searchBtn = driver.findElement(By.xpath("//button[@data-testid='search-button']"));
                    clickWithRetry(driver, searchBtn);
                } catch (Exception e) {
                    searchBox.sendKeys(Keys.ENTER);
                }

                waitForSearchResults(wait);
                Thread.sleep(1200);

                WebElement link = findProductLink(driver, wait, vpn);
                if (link == null) link = findProductLinkFallback(driver, wait, vpn);

                if (link == null) {
                    datasheetCell.setCellValue("Not Found");
                    statusCell.setCellValue("Failed (Not Found)");
                    System.out.println("Images: 0 | PDFs: 0");
                    System.out.println("Status: Failed (Not Found)");
                    System.out.println("----------------------------------------------------");
                    totalFailed++;
                    continue;
                }

                clickWithRetry(driver, link);
                boolean loaded = waitForProductLoaded(driver, wait, vpn);

                if (!loaded) {
                    try { ((JavascriptExecutor) driver).executeScript("arguments[0].click();", link); } 
                    catch (Exception ignored) {}
                    loaded = waitForProductLoaded(driver, wait, vpn);
                }

                if (!loaded) {
                    datasheetCell.setCellValue("Navigation Failed");
                    statusCell.setCellValue("Failed (Navigation)");
                    System.out.println("Images: 0 | PDFs: 0");
                    System.out.println("Status: Failed (Navigation)");
                    System.out.println("----------------------------------------------------");
                    totalFailed++;
                    continue;
                }

                scrollToLoadImages(driver);
                Thread.sleep(800);

                Set<String> imageUrls = extractImageUrls(driver);
                if (imageUrls.isEmpty()) imageUrls = extractImageUrlsFallback(driver);

                int imgCount = 0;
                for (String url : imageUrls) {
                    try (InputStream in = new URL(url).openStream()) {
                        BufferedImage img = ImageIO.read(in);
                        if (img == null) continue;
                        if (img.getWidth() < MIN_WIDTH || img.getHeight() < MIN_HEIGHT) continue;

                        imgCount++;
                        Path savePath = vpnFolder.resolve(sanitizeFilename(vpn) + "_image_" + imgCount + ".jpg");
                        ImageIO.write(img, "jpg", savePath.toFile());
                    } catch (Exception ex) {
                        System.out.println("Image download error for url: " + url + " -> " + ex.getMessage());
                    }
                }

                int pdfCount = 0;
                try {
                    String datasheetUrl = findDatasheetPdfUrl(driver);
                    if (datasheetUrl != null && !datasheetUrl.isBlank()) {
                        if (datasheetUrl.startsWith("/")) 
                            datasheetUrl = "https://www.nhp.com.au" + datasheetUrl;

                        Path savePath = vpnFolder.resolve(sanitizeFilename(vpn) + "_datasheet.pdf");
                        try (InputStream in = new URL(datasheetUrl).openStream()) {
                            Files.copy(in, savePath, StandardCopyOption.REPLACE_EXISTING);
                            pdfCount = 1;
                        } catch (Exception ex) {
                            System.out.println("PDF download failed: " + ex.getMessage());
                        }
                    }
                } catch (Exception ex) {
                    System.out.println("PDF detection error: " + ex.getMessage());
                }

                boolean imgFound = imgCount > 0;
                boolean pdfFound = pdfCount > 0;

                String status;
                if (!imgFound && !pdfFound) {
                    status = "Failed (Not Found)";
                    totalFailed++;
                } else if (!pdfFound) {
                    status = "Success (Images only)";
                    totalPartial++;
                } else if (!imgFound) {
                    status = "Success (PDF only)";
                    totalPartial++;
                } else {
                    status = "Success";
                    totalSuccess++;
                }

                datasheetCell.setCellValue("Images: " + imgCount + " | PDFs: " + pdfCount);
                statusCell.setCellValue(status);

                System.out.println("Images: " + imgCount + " | PDFs: " + pdfCount);
                System.out.println("Status: " + status);
                System.out.println("----------------------------------------------------");

            } catch (Exception e) {
                e.printStackTrace();
                datasheetCell.setCellValue("Error");
                statusCell.setCellValue("Failed");
                totalFailed++;
            }
        }

        if (fis != null) fis.close();
        try (FileOutputStream fos = new FileOutputStream(EXCEL_PATH)) {
            workbook.write(fos);
        }

        System.out.println("\n================ SUMMARY ================");
        System.out.println("Total Success : " + totalSuccess);
        System.out.println("Total Partial : " + totalPartial);
        System.out.println("Total Failed : " + totalFailed);
        System.out.println("=========================================");

    } catch (Exception e) {
        e.printStackTrace();
    } finally {
        try { if (fis != null) fis.close(); } catch (Exception ignored) {}
        try { if (workbook != null) workbook.close(); } catch (Exception ignored) {}
        try { driver.quit(); } catch (Exception ignored) {}
    }
}

// ------------------ Helpers ------------------

private static String sanitizeFilename(String s) {
    return s.replaceAll("[\\\\/:*?\"<>|]", "_");
}

private static void clickWithRetry(WebDriver driver, WebElement el) {
    int attempts = 0;
    while (attempts < 4) {
        try {
            el.click();
            return;
        } catch (ElementClickInterceptedException intercepted) {
            try {
                ((JavascriptExecutor) driver).executeScript("arguments[0].scrollIntoView(true);", el);
                Thread.sleep(400);
                ((JavascriptExecutor) driver).executeScript("arguments[0].click();", el);
                return;
            } catch (Exception ignored) {}
        } catch (StaleElementReferenceException stale) {
        } catch (Exception e) {
            try { ((JavascriptExecutor) driver).executeScript("arguments[0].click();", el); return; } 
            catch (Exception ignored) {}
        }
        attempts++;
        try { Thread.sleep(400); } catch (InterruptedException ignored) {}
    }
}

private static void waitForSearchResults(WebDriverWait wait) {
    try {
        wait.until(ExpectedConditions.or(
                ExpectedConditions.presenceOfElementLocated(By.xpath("//a[contains(@data-testid,'search-result')]")),
                ExpectedConditions.presenceOfElementLocated(By.xpath("//p[contains(@class,'font-semibold')]")),
                ExpectedConditions.presenceOfElementLocated(By.xpath("//div[contains(@class,'search-results') or contains(@class,'product-list')]"))
        ));
    } catch (Exception ignored) {}
}

private static WebElement findProductLink(WebDriver driver, WebDriverWait wait, String vpn) {
    try {
        List<WebElement> results = wait.until(ExpectedConditions.presenceOfAllElementsLocatedBy(
                By.xpath("//a[contains(@data-testid,'search-result') or contains(@class,'search-result') or contains(@class,'product-tile')]")
        ));

        for (WebElement r : results) {
            try {
                String text = r.getText();
                if (text == null) text = "";
                text = text.trim();
                if (equalsTokenInsensitive(text, vpn)) {
                    return r;
                }

                try {
                    List<WebElement> childs = r.findElements(By.xpath(".//*"));
                    for (WebElement c : childs) {
                        String ct = c.getText();
                        if (ct != null && equalsTokenInsensitive(ct.trim(), vpn)) return r;
                    }
                } catch (Exception ignored) {}
            } catch (StaleElementReferenceException ignored) {}
        }
    } catch (Exception ignored) {}
    return null;
}

private static WebElement findProductLinkFallback(WebDriver driver, WebDriverWait wait, String vpn) {
    try {
        List<WebElement> matches = driver.findElements(By.xpath("//*[contains(translate(text(),'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'), '" + vpn.toLowerCase() + "')]"));
        for (WebElement m : matches) {
            try {
                String txt = m.getText();
                if (txt != null && equalsTokenInsensitive(txt.trim(), vpn)) {
                    try {
                        WebElement a = m.findElement(By.xpath("ancestor::a[1]"));
                        if (a != null) return a;
                    } catch (Exception ignored) {}
                }
            } catch (StaleElementReferenceException ignored) {}
        }
    } catch (Exception ignored) {}
    return null;
}

private static boolean equalsTokenInsensitive(String text, String vpn) {
    if (text == null || vpn == null) return false;
    String lowerText = text.toLowerCase();
    String lowerVpn = vpn.toLowerCase();
    if (lowerText.equals(lowerVpn)) return true;
    if ((" " + lowerText + " ").contains(" " + lowerVpn + " ")) return true;
    if (lowerText.contains(lowerVpn)) return true;
    return false;
}

private static boolean waitForProductLoaded(WebDriver driver, WebDriverWait wait, String vpn) {
    try {
        int checks = 0;
        while (checks < 12) {
            try {
                if (!driver.findElements(By.cssSelector("img[data-testid='image-with-loader']")).isEmpty()) return true;
                if (!driver.findElements(By.xpath("//*[contains(normalize-space(.), '" + vpn + "')]")).isEmpty()) return true;
            } catch (Exception ignored) {}

            try { Thread.sleep(500); } catch (InterruptedException ignored) {}
            checks++;
        }
    } catch (Exception ignored) {}
    return false;
}

private static void scrollToLoadImages(WebDriver driver) {
    try {
        JavascriptExecutor js = (JavascriptExecutor) driver;
        long lastHeight = (long) js.executeScript("return document.body.scrollHeight");
        for (int i = 0; i < 10; i++) {
            js.executeScript("window.scrollBy(0, 700);");
            try { Thread.sleep(900); } catch (InterruptedException ignored) {}
            long newHeight = (long) js.executeScript("return document.body.scrollHeight");
            if (newHeight == lastHeight) break;
            lastHeight = newHeight;
        }
        try { js.executeScript("window.scrollBy(0, -200);"); } catch (Exception ignored) {}
    } catch (Exception ignored) {}
}

private static Set<String> extractImageUrls(WebDriver driver) {
    Set<String> urls = new LinkedHashSet<>();
    try {
        List<WebElement> imgs = driver.findElements(By.cssSelector("img[data-testid='image-with-loader']"));
        for (WebElement img : imgs) {
            try {
                String src = img.getAttribute("src");
                if (src == null || src.isBlank()) continue;
                if (src.startsWith("/")) src = "https://www.nhp.com.au" + src;
                urls.add(src);
            } catch (Exception ignored) {}
        }
    } catch (Exception ignored) {}
    return urls;
}

private static Set<String> extractImageUrlsFallback(WebDriver driver) {
    Set<String> urls = new LinkedHashSet<>();
    try {
        List<WebElement> imgs = driver.findElements(By.xpath("//img[contains(@src,'product') or contains(@src,'uploads') or contains(@class,'product-image') or contains(@class,'product__image')]"));
        for (WebElement img : imgs) {
            try {
                String src = img.getAttribute("src");
                if (src == null || src.isBlank()) continue;
                if (src.startsWith("/")) src = "https://www.nhp.com.au" + src;
                urls.add(src);
            } catch (Exception ignored) {}
        }
    } catch (Exception ignored) {}
    return urls;
}

private static String findDatasheetPdfUrl(WebDriver driver) {
    try {
        List<WebElement> candidates = driver.findElements(By.xpath("//a[contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'datasheet') or contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'download') or contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'data sheet') or contains(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'product datasheet')]"));
        for (WebElement a : candidates) {
            try {
                String href = a.getAttribute("href");
                if (href != null && href.toLowerCase().contains(".pdf")) return href;
            } catch (Exception ignored) {}
        }

        List<WebElement> pdfAnchors = driver.findElements(By.xpath("//a[contains(translate(@href,'ABCDEFGHIJKLMNOPQRSTUVWXYZ','abcdefghijklmnopqrstuvwxyz'), '.pdf')]"));
        for (WebElement a : pdfAnchors) {
            try {
                String text = a.getText() == null ? "" : a.getText().toLowerCase();
                String href = a.getAttribute("href");
                String parentText = "";
                try { parentText = a.findElement(By.xpath("..")).getText().toLowerCase(); } catch (Exception ignore) {}
                if (text.contains("data") || text.contains("sheet") || parentText.contains("data") || parentText.contains("sheet") || (href != null && href.toLowerCase().contains("datasheet"))) {
                    return href;
                }
            } catch (Exception ignored) {}
        }

        if (!pdfAnchors.isEmpty()) return pdfAnchors.get(0).getAttribute("href");

    } catch (Exception ignored) {}
    return null;
}
}