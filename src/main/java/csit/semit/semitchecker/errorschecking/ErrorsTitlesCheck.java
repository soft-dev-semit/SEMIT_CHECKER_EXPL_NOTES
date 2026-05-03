package csit.semit.semitchecker.errorschecking;

import csit.semit.semitchecker.errorschecking.titlecheckutils.HeadingOrderChecker;
import csit.semit.semitchecker.errorschecking.titlecheckutils.SectionFormattingChecker;
import csit.semit.semitchecker.serviceenums.StandardHeadings;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;

import java.util.*;
import java.util.stream.Collectors;

public class ErrorsTitlesCheck implements IErrorsCheckable {

    @Override
    public ErrorsList check(XWPFDocument xwpfDocument, CheckParams checkParams, String typeErrors) {
        ErrorsList errorsList = new ErrorsList(checkParams.getLocaleWord(), checkParams.getLocaleDoc(), typeErrors);
        SectionFormattingChecker sectionChecker = new SectionFormattingChecker();
        sectionChecker.checkSectionFormatting(xwpfDocument, checkParams, errorsList);
        if (errorsList.getErrors().isEmpty()) {
            HeadingOrderChecker headingChecker = new HeadingOrderChecker();
            headingChecker.checkHeadingOrder(xwpfDocument, checkParams, errorsList);
        }
        checkRequiredSections(xwpfDocument, checkParams, errorsList);
        return errorsList;
    }

    public static int getHeadingLevel(XWPFParagraph para, CheckParams checkParams) {
        String style = para.getStyle();
        if (style == null) {
            return 0;
        }

        ResourceBundle rb = ResourceBundle.getBundle("resourcesbundles/docstyles/docswordstyles", checkParams.getLocaleWord());
        String heading1 = rb.getString("H1");
        String heading2 = rb.getString("H2");
        String heading3 = rb.getString("H3");
        String heading4 = rb.getString("H4");

        String[] headingStyles = {heading1, heading2, heading3, heading4};
        int level = 1;
        for (String s : headingStyles) {
            if (style.equals(s)) {
                return level;
            }
            level++;
        }
        return 0;
    }

    public static boolean isStandardHeading(XWPFParagraph para, CheckParams checkParams) {
        boolean isStandardHeading = false;
        String text = para.getText().trim();

        // Перевіряємо чи це стандартний заголовок (ВСТУП, ВИСНОВКИ тощо)
        for (StandardHeadings heading : StandardHeadings.values()) {
            String localizedHeading = heading.getHeadingLocalized(checkParams);

            // Порівнюємо без урахування регістру
            if (text.equalsIgnoreCase(localizedHeading)) {
                isStandardHeading = true;
                break;
            }

            // Спеціальна перевірка для ДОДАТКІВ
            if (text.toUpperCase().startsWith(StandardHeadings.APPENDIX.getHeadingLocalized(checkParams).toUpperCase())) {
                isStandardHeading = true;
                break;
            }
        }

        // Повертаємо true тільки якщо це стандартний заголовок і має стиль Heading 1
        ResourceBundle rb = ResourceBundle.getBundle("resourcesbundles/docstyles/docswordstyles", checkParams.getLocaleWord());
        String heading1 = rb.getString("H1");
        return para.getStyle() != null && para.getStyle().equals(heading1) && isStandardHeading;
    }

    private void checkRequiredSections(XWPFDocument xwpfDocument, CheckParams checkParams, ErrorsList errorsList) {
        List<XWPFParagraph> paragraphList = xwpfDocument.getParagraphs();
        List<String> foundStandards = new ArrayList<>();
        String contentHeading = StandardHeadings.CONTENTS.getHeadingLocalized(checkParams).toUpperCase();
        String appendixHeadingPrefix = StandardHeadings.APPENDIX.getHeadingLocalized(checkParams).toUpperCase();

        for (XWPFParagraph para : paragraphList) {
            if (isStandardHeading(para, checkParams)) {
                foundStandards.add(para.getText().toUpperCase());
            }
        }

        List<String> standards = List.of(StandardHeadings.getAllHeadingsLocalized(checkParams));

        // Виключаємо ЗМІСТ і ДОДАТОК зі списку обов’язкових заголовків
        List<String> mandatoryStandards = standards.stream()
                .filter(h -> !h.toUpperCase().equals(contentHeading) && !h.toUpperCase().startsWith(appendixHeadingPrefix))
                .collect(Collectors.toList());

        // Перевіряємо лише наявність усіх обов’язкових заголовків
        for (String standard : mandatoryStandards) {
            if (!foundStandards.contains(standard)) {
                errorsList.addError(standard, "errorStandardHeadingWrongPlace");
            }
        }
    }
}
