import io.appium.java_client.windows.WindowsDriver;
import io.appium.java_client.windows.options.WindowsOptions;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;
import org.junit.jupiter.api.AfterEach;
import org.junit.jupiter.api.Assertions;
import org.junit.jupiter.api.BeforeEach;
import org.junit.jupiter.api.Test;
import org.openqa.selenium.Keys;
import org.openqa.selenium.WebElement;
import java.awt.Robot;
import java.awt.Toolkit;
import java.awt.datatransfer.StringSelection;
import java.awt.event.KeyEvent;
import java.io.File;
import java.io.FileInputStream;
import java.io.IOException;
import java.net.URL;
import java.time.LocalDateTime;
import java.time.format.DateTimeFormatter;

public class WordTest {

    private WindowsDriver driver;

    private final String EXPECTED_TEXT = "Данный документ создан автоматически для проверки функционала продукта";
    private final String FILE_PATH = System.getProperty("user.dir") + "\\TC01.docx";
    private final String WORD_PATH = "C:\\Program Files\\Microsoft Office\\root\\Office16\\WINWORD.EXE";

    // Вывод логов
    private void log(String message) {
        String timestamp = LocalDateTime.now().format(DateTimeFormatter.ofPattern("HH:mm:ss"));
        System.out.println("[" + timestamp + "] [INFO] " + message);
    }

    @BeforeEach
    public void setUp() throws Exception {
        log("Выполняется подготовка к тесту.");
        File file = new File(FILE_PATH);
        if (file.exists()) {
            if (file.delete()) log("Старый файл удалён: " + FILE_PATH);
        }

        WindowsOptions options = new WindowsOptions();
        options.setApp(WORD_PATH);
        options.setCapability("appium:deviceName", "WindowsPC");
        options.setCapability("appium:automationName", "Windows");
        options.setCapability("appium:ms:waitForAppLaunch", 10);
        options.setPlatformName("Windows");

        log("Запуск MS Word по пути: " + WORD_PATH);
        driver = new WindowsDriver(new URL("http://127.0.0.1:4723/"), options);
        log("Сессия Appium успешно создана.");
    }

    @Test
    public void testCreateAndSaveWordDocument() throws Exception {
        Robot robot = new Robot();
        // 2. Создание нового документа
        try {
            log("Поиск кнопки 'Новый документ'");
            WebElement blankDocBtn = driver.findElement(io.appium.java_client.AppiumBy.name("Новый документ"));
            blankDocBtn.click();
            log("Нажата кнопка 'Новый документ'.");
        } catch (Exception e) {
            log("Стартовый экран не найден.");
        }

        // 3. Ввод текста в файл
        log("Поиск области редактирования");
        WebElement documentArea = driver.findElement(io.appium.java_client.AppiumBy.className("_WwG"));
        log("Ввод текста: \"" + EXPECTED_TEXT + "\"");
        documentArea.sendKeys(EXPECTED_TEXT);
        log("Текст успешно введён.");

        // 4. Сохранение документа через CTRL+S
        log("Нажатие CTRL+S для сохранения файла.");
        documentArea.sendKeys(Keys.chord(Keys.CONTROL, "s"));


        robot.keyPress(KeyEvent.VK_TAB);
        robot.keyRelease(KeyEvent.VK_TAB);
        robot.keyPress(KeyEvent.VK_TAB);
        robot.keyRelease(KeyEvent.VK_TAB);
        robot.keyPress(KeyEvent.VK_TAB);
        robot.keyRelease(KeyEvent.VK_TAB);
        robot.keyPress(KeyEvent.VK_ENTER);
        robot.keyRelease(KeyEvent.VK_ENTER);

        log("Прокрутка списка вниз до 'Другие места'.");
        robot.keyPress(KeyEvent.VK_END);
        robot.keyRelease(KeyEvent.VK_END);
        Thread.sleep(500);
        robot.keyPress(KeyEvent.VK_ENTER);
        robot.keyRelease(KeyEvent.VK_ENTER);
        Thread.sleep(2000);

        log("Поиск и нажатие кнопки 'Обзор'.");
        try {
            // В этом окне кнопка "Обзор" обычно имеет Name "Обзор"
            WebElement browseBtn = driver.findElement(io.appium.java_client.AppiumBy.name("Обзор"));
            browseBtn.click();
        } catch (Exception e) {
            log("Кнопка 'Обзор' не найдена.");
            driver.quit();
            log("Тест завершён с ошибкой.");
        }
        Thread.sleep(2000);


        log("Вставка полного пути: " + FILE_PATH);
        StringSelection stringSelection = new StringSelection(FILE_PATH);
        Toolkit.getDefaultToolkit().getSystemClipboard().setContents(stringSelection, null);

        // Вставка пути через Ctrl+V
        robot.keyPress(KeyEvent.VK_CONTROL);
        robot.keyPress(KeyEvent.VK_V);
        robot.keyRelease(KeyEvent.VK_V);
        robot.keyRelease(KeyEvent.VK_CONTROL);
        Thread.sleep(1000);

        // Нажатие Сохранить
        robot.keyPress(KeyEvent.VK_ENTER);
        robot.keyRelease(KeyEvent.VK_ENTER);
        log("Файл сохранён.");

        Thread.sleep(2000);

        // ШАГ 5: Закрыть документ
        log("Закрытие документа через ALT+F4.");
        Thread.sleep(1000); // Короткая пауза, чтобы Word успел завершить процесс записи
        robot.keyPress(KeyEvent.VK_ALT);
        robot.keyPress(KeyEvent.VK_F4);
        robot.keyRelease(KeyEvent.VK_F4);
        robot.keyRelease(KeyEvent.VK_ALT);

        Thread.sleep(3000);

        // Шаг 6-7: Проверка
        log("Проверка наличия файла на диске.");
        Assertions.assertTrue(new File(FILE_PATH).exists(), "Ошибка: файл не найден!");
        log("Файл физически существует.");

        log("Чтение содержимого файла для проверки текста.");
        String actualText = readTextFromDocx(FILE_PATH);

        Assertions.assertTrue(actualText.contains(EXPECTED_TEXT), "Ошибка: текст в файле не совпадает!");
        log("Проверка успешно завершена: текст в файле корректен.");
    }

    @AfterEach
    public void tearDown() {
        if (driver != null) {
            log("Закрытие сессии драйвера и приложения.");
            driver.quit();
            log("Тест завершён.");
        }
    }

    private String readTextFromDocx(String filePath) {
        try (FileInputStream fis = new FileInputStream(filePath);
             XWPFDocument document = new XWPFDocument(fis)) {
            StringBuilder sb = new StringBuilder();
            for (XWPFParagraph p : document.getParagraphs()) {
                sb.append(p.getText());
            }
            log("Файл успешно прочитан. Количество символов: " + sb.length());
            return sb.toString();
        } catch (IOException e) {
            log("ошибка при чтении файла: " + e.getMessage());
            throw new RuntimeException(e);
        }
    }
}