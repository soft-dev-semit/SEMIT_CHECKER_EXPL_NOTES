package csit.semit.semitchecker;

import csit.semit.semitchecker.errorschecking.*;
import org.apache.poi.xwpf.usermodel.*;
import org.junit.jupiter.api.Test;


import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.Locale;

public class TableCheckTest {

    @Test
    void showTableCellStyles() throws IOException {
        System.out.println("---------- Checking table cell styles output in ukrainian ----------");
        Path path = Paths.get(TestFileNamesCatalog.tables_figures_test_ua_ua);
        XWPFDocument document = new XWPFDocument(Files.newInputStream(path));
        CheckParams params = new CheckParams();
        params.setLocaleDoc(Locale.forLanguageTag("uk"));
        params.setLocaleWord(Locale.forLanguageTag("uk"));
        for (XWPFTableRow row : document.getTables().get(0).getRows()) {
            for (XWPFTableCell cell : row.getTableCells()) {
                for (XWPFParagraph paragraph : cell.getParagraphs()) {
                    System.out.println(paragraph.getText() + "\tStyle : " + paragraph.getStyle());
                    for (XWPFRun run : paragraph.getRuns()) {
                        System.out.println("Color : " + run.getColor());
                    }
                }
            }
        }

    }

    @Test
    void testCheckTableNamesUaEn() throws IOException {
        System.out.println("---------- Checking table names doc:en, word:ua ----------");
        Path path = Paths.get(TestFileNamesCatalog.tables_figures_test_ua_en);
        XWPFDocument document = new XWPFDocument(Files.newInputStream(path));
        CheckParams params = new CheckParams();
        params.setLocaleDoc(Locale.forLanguageTag("en"));
        params.setLocaleWord(Locale.forLanguageTag("uk"));
        ErrorsList errors = new ErrorsTablesCheck().check(document, params, "table");
        for (CheckError error : errors.getErrors()) {
            System.out.println(error);
        }
    }@Test
    void testCheckTableNamesEnEn() throws IOException {
        System.out.println("---------- Checking table names doc:en, word:en ----------");
        Path path = Paths.get(TestFileNamesCatalog.tables_figures_test_en_en);
        XWPFDocument document = new XWPFDocument(Files.newInputStream(path));
        CheckParams params = new CheckParams();
        params.setLocaleDoc(Locale.forLanguageTag("en"));
        params.setLocaleWord(Locale.forLanguageTag("en"));
        ErrorsList errors = new ErrorsTablesCheck().check(document, params, "table");
        for (CheckError error : errors.getErrors()) {
            System.out.println(error);
        }
    }

    @Test
    void testCheckTableNamesUaUa() throws IOException {
        System.out.println("---------- Checking table names in doc:ua, word:ua ----------");
        Path path = Paths.get(TestFileNamesCatalog.tables_figures_test_ua_ua);
        XWPFDocument document = new XWPFDocument(Files.newInputStream(path));
        CheckParams params = new CheckParams();
        params.setLocaleDoc(Locale.forLanguageTag("uk"));
        params.setLocaleWord(Locale.forLanguageTag("uk"));
        ErrorsList errors = new ErrorsTablesCheck().check(document, params, "table");
        for (CheckError error : errors.getErrors()) {
            System.out.println(error);
        }
    }

    @Test
    void testCheckTableNamesEnUa() throws IOException {
        System.out.println("---------- Checking table names in doc:ua, word:en ----------");
        Path path = Paths.get(TestFileNamesCatalog.tables_figures_test_en_ua);
        XWPFDocument document = new XWPFDocument(Files.newInputStream(path));
        CheckParams params = new CheckParams();
        params.setLocaleDoc(Locale.forLanguageTag("uk"));
        params.setLocaleWord(Locale.forLanguageTag("en"));
        ErrorsList errors = new ErrorsTablesCheck().check(document, params, "table");
        for (CheckError error : errors.getErrors()) {
            System.out.println(error);
        }
    }
}
