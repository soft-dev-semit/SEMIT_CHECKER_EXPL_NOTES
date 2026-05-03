package csit.semit.semitchecker.errorschecking.titlecheckutils;

import csit.semit.semitchecker.errorschecking.CheckParams;
import csit.semit.semitchecker.errorschecking.ErrorsList;
import csit.semit.semitchecker.errorschecking.ErrorsTitlesCheck;
import csit.semit.semitchecker.serviceenums.HeadingRegexes;
import org.apache.poi.xwpf.usermodel.*;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

import java.math.BigInteger;
import java.util.List;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class SectionFormattingChecker {
    private static final int REQUIRED_SPACING_BEFORE_AFTER = 21 * 20; // 21 пт у twips (1 пт = 20 twips)

    public void checkSectionFormatting(XWPFDocument xwpfDocument, CheckParams checkParams, ErrorsList errorsList) {
        List<XWPFParagraph> paragraphList = xwpfDocument.getParagraphs();

        for (int i = 1; i < paragraphList.size() - 1; i++) {
            XWPFParagraph para = paragraphList.get(i);
            int level = ErrorsTitlesCheck.getHeadingLevel(para, checkParams);

            if (level == 0) continue;

            String text = para.getText().trim();
            XWPFParagraph prevPara = paragraphList.get(i - 1);
            XWPFParagraph nextPara = paragraphList.get(i + 1);

            validateHeadingFormat(para, text, level, checkParams, errorsList);

            if (level == 1) {
                boolean startsNewPage = checkSectionBreak(para, paragraphList, i, xwpfDocument);
                checkLevel1Spacing(para, text, prevPara, nextPara, startsNewPage, errorsList);
            } else {
                checkLowerLevelSpacing(para, text, prevPara, nextPara, level, errorsList);
            }
        }
    }

    // Перевірка наявності розривів у runs (br елементи та lastRenderedPageBreak)
    private boolean hasPageBreakInRun(XWPFRun run) {
        // Перевіряємо наявність break character (код 12 або '\f')
        String text = run.getText(0);
        if (text != null && text.contains("\f")) {
            return true;
        }

        if (run.getCTR() == null) {
            return false;
        }

        // Перевіряємо CTR на наявність br елементів
        CTBr[] breakElements = run.getCTR().getBrArray();
        if (breakElements != null && breakElements.length > 0) {
            // Перевіряємо атрибут type зі значенням "page"
            for (CTBr br : breakElements) {
                if (br.isSetType() && "page".equals(br.getType().toString())) {
                    return true;
                }
            }
            // Якщо є будь-які br елементи, вважаємо це розривом
            return true;
        }

        // Перевіряємо наявність lastRenderedPageBreak через XML структуру
        XmlObject xmlObj = run.getCTR();
        Node node = xmlObj.getDomNode();
        NodeList childNodes = node.getChildNodes();
        for (int i = 0; i < childNodes.getLength(); i++) {
            Node childNode = childNodes.item(i);
            if ("lastRenderedPageBreak".equals(childNode.getLocalName())) {
                return true;
            }
        }

        return false;
    }

    // Перевірка наявності розривів у всіх runs абзацу
    private boolean hasPageBreakInParagraph(XWPFParagraph para) {
        for (XWPFRun run : para.getRuns()) {
            if (hasPageBreakInRun(run)) {
                return true;
            }
        }
        return false;
    }

    // Допоміжний метод для перевірки розриву сторінки
    public boolean checkSectionBreak(XWPFParagraph para, List<XWPFParagraph> paragraphs, int index, XWPFDocument document) {
        if (index <= 0) {
            return true; // Перший абзац завжди вважаємо на новій сторінці
        }

        // Перевіряємо наявність розриву сторінки у попередніх абзацах
        XWPFParagraph prevPara = paragraphs.get(index - 1);

        // 1. Перевіряємо атрибути секції
        if (prevPara.getCTP() != null && prevPara.getCTP().getPPr() != null) {
            if (prevPara.getCTP().getPPr().isSetSectPr()) {
                // Є секція з розривом сторінки
                return true;
            }
        }

        // 2. Перевіряємо розриви сторінок у самих runs попереднього абзацу
        if (hasPageBreakInParagraph(prevPara)) {
            return true;
        }

        // 3. Перевіряємо також поточний абзац
        if (para.getCTP() != null && para.getCTP().getPPr() != null) {
            if (para.getCTP().getPPr().isSetPageBreakBefore()) {
                return true;
            }
        }

        // 4. Перевіряємо стиль для page-break-before у поточному абзаці
        if (para.getStyle() != null) {
            XWPFStyle style = para.getDocument().getStyles().getStyle(para.getStyle());
            if (style != null && style.getCTStyle() != null && style.getCTStyle().getPPr() != null) {
                if (style.getCTStyle().getPPr().isSetPageBreakBefore()) {
                    return true;
                }
            }
        }

        // 5. Перевіряємо розриви сторінок у попередніх абзацах (для випадків з <br> без явного типу)
        for (int i = index - 1; i >= 0; i--) {
            XWPFParagraph p = paragraphs.get(i);

            // Якщо абзац з текстом, далі не шукаємо
            if (!p.getText().trim().isEmpty() && i < index - 1) {
                break;
            }

            if (hasPageBreakInParagraph(p)) {
                return true;
            }
        }

        // 6. Перевірка на розрив секції в документі
        if (document != null && document.getDocument() != null &&
                document.getDocument().getBody() != null &&
                document.getDocument().getBody().isSetSectPr()) {

            // Перевіряємо document body section properties
            CTSectPr sectPr = document.getDocument().getBody().getSectPr();

            if (sectPr != null && sectPr.isSetType()) {
                CTSectType sectType = sectPr.getType();
                if (sectType != null && sectType.isSetVal() &&
                        "nextPage".equals(sectType.getVal().toString())) {
                    return true;
                }
            }
        }

        return false;
    }

    // Отримання значення інтервалу після (afterObj) з прямих властивостей абзацу
    private BigInteger getSpacingValueFromParagraphProperties(XWPFParagraph para) {
        if (para.getCTP().getPPr() != null && para.getCTP().getPPr().getSpacing() != null) {
            Object afterObj = para.getCTP().getPPr().getSpacing().getAfter();
            return (afterObj instanceof BigInteger) ? (BigInteger) afterObj : null;
        }
        return null;
    }

    // Отримання значення інтервалу з стилю абзацу
    private BigInteger getSpacingValueFromStyle(XWPFParagraph para) {
        if (para.getStyle() != null) {
            XWPFStyle style = para.getDocument().getStyles().getStyle(para.getStyle());
            if (style != null && style.getCTStyle() != null) {
                CTStyle ctStyle = style.getCTStyle();
                if (ctStyle.getPPr() != null && ctStyle.getPPr().getSpacing() != null) {
                    Object afterObj = ctStyle.getPPr().getSpacing().getAfter();
                    return (afterObj instanceof BigInteger) ? (BigInteger) afterObj : null;
                }
            }
        }
        return null;
    }

    // Перевірка, чи значення інтервалу достатнім
    private boolean hasSufficientSpacing(BigInteger spacingValue) {
        return spacingValue != null && spacingValue.intValue() >= REQUIRED_SPACING_BEFORE_AFTER;
    }

    private void checkLevel1Spacing(XWPFParagraph para, String text,
                                    XWPFParagraph prevPara, XWPFParagraph nextPara,
                                    boolean startsNewPage, ErrorsList errorsList) {
        if (!startsNewPage) {
            errorsList.addError(text, "errorHeading1NotOnNewPage");
            if (!hasSpacingBefore(prevPara)) {
                errorsList.addError(text, "errorNoEmptyLineBeforeHeading");
            }
        }
        if (!hasSpacingAfter(para, nextPara)) {
            errorsList.addError(text, "errorNoEmptyLineAfterHeading");
        }
    }

    private void checkLowerLevelSpacing(XWPFParagraph para, String text,
                                        XWPFParagraph prevPara, XWPFParagraph nextPara,
                                        int level, ErrorsList errorsList) {
        if (hasSpacingAfter(para, nextPara)) {
            errorsList.addError(text, "errorEmptyLineAfterHeading");
        }

        boolean missingSpaceBefore = !hasSpacingBefore(prevPara);
        boolean unexpectedSpaceBefore = hasSpacingBefore(prevPara);

        if (level == 2 && missingSpaceBefore) {
            errorsList.addError(text, "errorNoEmptyLineBeforeHeading");
        } else if (level > 2 && unexpectedSpaceBefore) {
            errorsList.addError(text, "errorEmptyLineBeforeHeading");
        }
    }

    // Перевірка, чи є інтервал перед абзацем (21 пт або порожній наступний рядок)
    private boolean hasSpacingBefore(XWPFParagraph prevPara) {
        if (prevPara.getText().isEmpty()) return true;

        BigInteger spacingValue = getSpacingValueFromParagraphProperties(prevPara);
        if (hasSufficientSpacing(spacingValue)) return true;

        return hasSufficientSpacing(getSpacingValueFromStyle(prevPara));
    }

    // Перевірка, чи є інтервал після абзацу (21 пт або порожній наступний рядок)
    private boolean hasSpacingAfter(XWPFParagraph para, XWPFParagraph nextPara) {
        if (nextPara.getText().isEmpty()) return true;

        BigInteger spacingValue = getSpacingValueFromParagraphProperties(para);
        if (hasSufficientSpacing(spacingValue)) return true;

        return hasSufficientSpacing(getSpacingValueFromStyle(para));
    }

    // Перевірка формату заголовка та додавання помилок при наявності
    private void validateHeadingFormat(XWPFParagraph para, String text, int level, CheckParams checkParams, ErrorsList errorsList) {
        if (!ErrorsTitlesCheck.isStandardHeading(para, checkParams)) {
            try {
                Pattern pattern = Pattern.compile(HeadingRegexes.HEADING_PATTERN.getRegex());
                Matcher matcher = pattern.matcher(text);
                if (!matcher.matches()) {
                    if (text.matches(HeadingRegexes.PERIOD_AFTER_LAST_WORD_PATTERN.getRegex())) {
                        errorsList.addError(text, "errorHeadingHasPeriodInTheEnd");
                    } else if (text.matches(HeadingRegexes.PERIOD_AFTER_NUMBER_PATTERN.getRegex())) {
                        errorsList.addError(text, "errorHeadingHasPeriodAfterNumber");
                    } else {
                        errorsList.addError(text, "errorHeadingInvalidFormat");
                    }
                } else {
                    int actualLevel = matcher.group(1).split("\\.").length;
                    if (actualLevel != level) {
                        errorsList.addError(text.toUpperCase(), "errorIncorrectActualHeadingLevel");
                    }
                }
            } catch (Exception e) {
                errorsList.addError(text, "errorHeadingInvalidFormat");
            }
        }
    }
}
