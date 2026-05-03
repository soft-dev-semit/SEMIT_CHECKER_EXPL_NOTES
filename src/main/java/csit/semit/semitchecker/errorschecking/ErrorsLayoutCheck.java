package csit.semit.semitchecker.errorschecking;

import org.apache.poi.xwpf.usermodel.*;
import org.apache.xmlbeans.XmlObject;
import org.openxmlformats.schemas.wordprocessingml.x2006.main.*;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

import java.util.*;

public class ErrorsLayoutCheck implements IErrorsCheckable {
    private static final double TWENTIETHS_PER_MM = 56.693; // 1 мм через одиницю виміру у Word
    private static final int A4_WIDTH_MM = 210;
    private static final int A4_HEIGHT_MM = 297;
    private static final int TOP_BOTTOM_MARGIN_MM = 20; // зверху, знизу
    private static final int MIN_LEFT_MARGIN_MM = 30;  // ліворуч
    private static final int MAX_LEFT_MARGIN_MM = 35;
    private static final int MIN_RIGHT_MARGIN_MM = 10; // праворуч
    private static final int MAX_RIGHT_MARGIN_MM = 15;
    private static final double EPSILON = TWENTIETHS_PER_MM * 0.5; // допустима похибка в 0.5 мм

    @Override
    public ErrorsList check(XWPFDocument xwpfDocument, CheckParams checkParams, String typeErrors) {
        ErrorsList errorsList = new ErrorsList(checkParams.getLocaleWord(), checkParams.getLocaleDoc(), typeErrors);
        checkA4Format(xwpfDocument, errorsList, checkParams);
        checkPageMargins(xwpfDocument, errorsList, checkParams);
        return errorsList;
    }

    private Map<String, List<?>> getAllSectionProperties(XWPFDocument xwpfDocument, CheckParams checkParams) {
        List<CTSectPr> sectPrList = new ArrayList<>();
        List<String> textList = new ArrayList<>();
        List<XWPFParagraph> paragraphs = xwpfDocument.getParagraphs();
        String h1StyleId = ResourceBundle.getBundle("resourcesbundles/docstyles/docswordstyles", checkParams.getLocaleWord()).getString("H1");

        // Додаємо основну секцію документу
        CTSectPr docSectPr = xwpfDocument.getDocument().getBody().getSectPr();
        if (docSectPr != null) {
            sectPrList.add(docSectPr);
            textList.add("mainSection");
        }

        // Створюємо список для відстеження доданих H1 секцій
        List<Integer> h1SectionIndexes = new ArrayList<>();

        // Проходимо через всі параграфи
        for (int paraIndex = 0; paraIndex < paragraphs.size(); paraIndex++) {
            XWPFParagraph paragraph = paragraphs.get(paraIndex);
            processParagraph(paragraph, paraIndex, paragraphs, docSectPr, sectPrList, textList, h1StyleId, h1SectionIndexes);
        }

        // Повертаємо Map з двома списками
        Map<String, List<?>> result = new HashMap<>();
        result.put("sections", sectPrList);
        result.put("texts", textList);
        return result;
    }

    private void processParagraph(XWPFParagraph paragraph, int paraIndex, List<XWPFParagraph> paragraphs,
                                  CTSectPr docSectPr, List<CTSectPr> sectPrList, List<String> textList,
                                  String h1StyleId, List<Integer> h1SectionIndexes) {
        // 1. Перевіряємо наявність sectPr у параграфі
        CTSectPr sectPr = getParagraphSectPr(paragraph);
        if (sectPr != null && !sectPrList.contains(sectPr)) {
            sectPrList.add(sectPr);
            textList.add(paragraph.getText());
            return;
        }

        // 2. Перевіряємо стиль параграфа та умови розриву сторінки
        SectionDetectionResult detectionResult = detectNewSection(paragraph, paraIndex, paragraphs, h1StyleId);

        // 3. Перевіряємо runs на розриви сторінок (для не-H1 параграфів)
        if (!detectionResult.isNewSection()) {
            detectionResult = detectPageBreakInRuns(paragraph);
        }

        // Якщо знайдено нову секцію
        if (detectionResult.isNewSection()) {
            addNewSection(paragraph, paraIndex, paragraphs, docSectPr, sectPrList, textList,
                    h1SectionIndexes, detectionResult.getSectionReason());
        }
    }

    private CTSectPr getParagraphSectPr(XWPFParagraph paragraph) {
        return paragraph.getCTP().getPPr() != null ? paragraph.getCTP().getPPr().getSectPr() : null;
    }

    private SectionDetectionResult detectNewSection(XWPFParagraph paragraph, int paraIndex,
                                                    List<XWPFParagraph> paragraphs, String h1StyleId) {
        if (paragraph.getCTP() == null || paragraph.getCTP().getPPr() == null) {
            return SectionDetectionResult.notASection();
        }

        // Перевіряємо прямий pageBreakBefore
        if (paragraph.getCTP().getPPr().isSetPageBreakBefore()) {
            return SectionDetectionResult.newSection("параграф має pageBreakBefore");
        }

        // Перевіряємо стиль параграфа на H1
        if (paragraph.getCTP().getPPr().isSetPStyle()) {
            String styleId = paragraph.getCTP().getPPr().getPStyle().getVal();
            if (h1StyleId.equals(styleId)) {
                return detectH1PageBreak(paragraph, paraIndex, paragraphs);
            }
        }

        return SectionDetectionResult.notASection();
    }

    private SectionDetectionResult detectH1PageBreak(XWPFParagraph paragraph, int paraIndex,
                                                     List<XWPFParagraph> paragraphs) {
        // Для H1 перевіряємо додаткові умови
        // Перевіряємо наявність lastRenderedPageBreak у runs цього параграфа
        String pageBreakType = findLastRenderedPageBreakInRuns(paragraph.getRuns());
        if (pageBreakType != null) {
            return SectionDetectionResult.newSection("параграф має стиль H1 з розривом сторінки (" + pageBreakType + ")");
        }

        // Перевіряємо наявність CTBr з типом page у runs цього параграфа
        pageBreakType = findCtBrPageBreakInRuns(paragraph.getRuns(), "поточному параграфі");
        if (pageBreakType != null) {
            return SectionDetectionResult.newSection("параграф має стиль H1 з розривом сторінки (" + pageBreakType + ")");
        }

        // Перевіряємо наявність розриву сторінки у попередньому параграфі
        if (paraIndex > 0) {
            XWPFParagraph prevParagraph = paragraphs.get(paraIndex - 1);
            pageBreakType = findCtBrPageBreakInRuns(prevParagraph.getRuns(), "попередньому параграфі");
            if (pageBreakType != null) {
                return SectionDetectionResult.newSection("параграф має стиль H1 з розривом сторінки (" + pageBreakType + ")");
            }

            // Перевіряємо наявність sectPr у попередньому параграфі (нова секція після sectPr)
            CTSectPr prevSectPr = getParagraphSectPr(prevParagraph);
            if (prevSectPr != null) {
                return SectionDetectionResult.newSection("параграф має стиль H1 з розривом сторінки (sectPr у попередньому параграфі)");
            }
        }

        return SectionDetectionResult.notASection();
    }

    private String findLastRenderedPageBreakInRuns(List<XWPFRun> runs) {
        for (XWPFRun run : runs) {
            if (run.getCTR() == null) continue;
            XmlObject xmlObj = run.getCTR();
            Node node = xmlObj.getDomNode();
            NodeList childNodes = node.getChildNodes();
            for (int j = 0; j < childNodes.getLength(); j++) {
                Node childNode = childNodes.item(j);
                if ("lastRenderedPageBreak".equals(childNode.getLocalName())) {
                    return "lastRenderedPageBreak у поточному параграфі";
                }
            }
        }
        return null;
    }

    private String findCtBrPageBreakInRuns(List<XWPFRun> runs, String location) {
        for (XWPFRun run : runs) {
            if (run.getCTR() == null) continue;
            CTBr[] breakElements = run.getCTR().getBrArray();
            if (breakElements == null || breakElements.length == 0) continue;
            for (CTBr br : breakElements) {
                if (br.isSetType() && "page".equals(br.getType().toString())) {
                    return "CTBr page у " + location;
                }
            }
        }
        return null;
    }

    private SectionDetectionResult detectPageBreakInRuns(XWPFParagraph paragraph) {
        for (int runIndex = 0; runIndex < paragraph.getRuns().size(); runIndex++) {
            XWPFRun run = paragraph.getRuns().get(runIndex);

            // Перевіряємо символ розриву сторінки \f
            String text = run.getText(0);
            if (text != null && text.contains("\f")) {
                return SectionDetectionResult.newSection("знайдено символ розриву сторінки \\f у run " + runIndex);
            }

            if (run.getCTR() == null) continue;

            // Перевіряємо CTBr елементи на "page"
            CTBr[] breakElements = run.getCTR().getBrArray();
            if (breakElements != null && breakElements.length > 0) {
                for (CTBr br : breakElements) {
                    if (br.isSetType() && "page".equals(br.getType().toString())) {
                        return SectionDetectionResult.newSection("знайдено CTBr з типом page у run " + runIndex);
                    }
                }
            }

            // Перевіряємо lastRenderedPageBreak
            XmlObject xmlObj = run.getCTR();
            Node node = xmlObj.getDomNode();
            NodeList childNodes = node.getChildNodes();
            for (int j = 0; j < childNodes.getLength(); j++) {
                Node childNode = childNodes.item(j);
                if ("lastRenderedPageBreak".equals(childNode.getLocalName())) {
                    return SectionDetectionResult.newSection("знайдено lastRenderedPageBreak у run " + runIndex);
                }
            }
        }
        return SectionDetectionResult.notASection();
    }

    private void addNewSection(XWPFParagraph paragraph, int paraIndex, List<XWPFParagraph> paragraphs,
                               CTSectPr docSectPr, List<CTSectPr> sectPrList, List<String> textList,
                               List<Integer> h1SectionIndexes, String sectionReason) {
        CTSectPr newSectPr = findNearestSectPr(paraIndex, paragraphs, docSectPr);

        // Для H1 параграфів завжди додаємо як нову секцію (дозволяємо дублікати)
        if (newSectPr != null && sectionReason.contains("стиль H1")) {
            sectPrList.add(newSectPr);
            textList.add(paragraph.getText());
            h1SectionIndexes.add(paraIndex);
        }
        // Для інших типів секцій додаємо тільки якщо sectPr унікальна
        else if (newSectPr != null && !sectPrList.contains(newSectPr)) {
            sectPrList.add(newSectPr);
            textList.add(paragraph.getText());
        }
    }

    private CTSectPr findNearestSectPr(int paraIndex, List<XWPFParagraph> paragraphs, CTSectPr docSectPr) {
        // Шукаємо найближчу sectPr після цього параграфа
        for (int i = paraIndex; i < paragraphs.size(); i++) {
            XWPFParagraph p = paragraphs.get(i);
            CTSectPr candidateSectPr = getParagraphSectPr(p);
            if (candidateSectPr != null) {
                return candidateSectPr;
            }
        }
        // Якщо не знайшли sectPr після, використовуємо основну секцію документу
        return docSectPr;
    }

    private String resolveSectionText(String section, String rawText, CheckParams checkParams) {
        String sectionText = section + " " + rawText;
        if ("mainSection".equals(rawText)) {
            sectionText = ResourceBundle.getBundle("resourcesbundles/docskeywords/docskeywords", checkParams.getLocaleInterface()).getString("mainSection");
        }
        return sectionText;
    }

    private void checkA4Format(XWPFDocument xwpfDocument, ErrorsList errorsList, CheckParams checkParams) {
        Map<String, List<?>> result = getAllSectionProperties(xwpfDocument, checkParams);

        List<CTSectPr> sectPrList = (List<CTSectPr>) result.get("sections");
        List<String> textsList = (List<String>) result.get("texts");

        String section = ResourceBundle.getBundle("resourcesbundles/docskeywords/docskeywords", checkParams.getLocaleInterface()).getString("section");

        for (int i = 0; i < sectPrList.size(); i++) {
            CTSectPr sectPr = sectPrList.get(i);
            if (sectPr == null) continue;

            String sectionText = resolveSectionText(section, textsList.get(i), checkParams);
            CTPageSz pgSz = sectPr.getPgSz();
            if (pgSz != null && !isCorrectA4Format(pgSz, sectPr)) {
                errorsList.addError(sectionText, "errorPageFormatIncorrect");
            }
        }
    }

    private boolean isCorrectA4Format(CTPageSz pgSz, CTSectPr sectPr) {
        double width = ((Number) pgSz.getW()).doubleValue();
        double height = ((Number) pgSz.getH()).doubleValue();
        double expectedWidth = A4_WIDTH_MM * TWENTIETHS_PER_MM;
        double expectedHeight = A4_HEIGHT_MM * TWENTIETHS_PER_MM;

        if (isLandscapeOrientation(sectPr)) {
            return Math.abs(height - expectedWidth) <= EPSILON && Math.abs(width - expectedHeight) <= EPSILON;
        }
        return Math.abs(width - expectedWidth) <= EPSILON && Math.abs(height - expectedHeight) <= EPSILON;
    }

    private void checkPageMargins(XWPFDocument xwpfDocument, ErrorsList errorsList, CheckParams checkParams) {
        Map<String, List<?>> result = getAllSectionProperties(xwpfDocument, checkParams);

        List<CTSectPr> sectPrList = (List<CTSectPr>) result.get("sections");
        List<String> textsList = (List<String>) result.get("texts");

        String section = ResourceBundle.getBundle("resourcesbundles/docskeywords/docskeywords", checkParams.getLocaleInterface()).getString("section");

        for (int i = 0; i < sectPrList.size(); i++) {
            CTSectPr sectPr = sectPrList.get(i);
            if (sectPr == null) continue;

            String sectionText = resolveSectionText(section, textsList.get(i), checkParams);
            CTPageSz pgSz = sectPr.getPgSz();
            if (pgSz == null) continue;

            CTPageMar pgMar = sectPr.getPgMar();
            if (pgMar != null && !isCorrectMargins(pgMar, sectPr)) {
                errorsList.addError(sectionText, "errorIncorrectMargins");
            }
        }
    }

    private boolean isCorrectMargins(CTPageMar pgMar, CTSectPr sectPr) {
        double left = ((Number) pgMar.getLeft()).doubleValue();
        double right = ((Number) pgMar.getRight()).doubleValue();
        double top = ((Number) pgMar.getTop()).doubleValue();
        double bottom = ((Number) pgMar.getBottom()).doubleValue();
        double topBottom = TOP_BOTTOM_MARGIN_MM * TWENTIETHS_PER_MM;
        double minLeft = MIN_LEFT_MARGIN_MM * TWENTIETHS_PER_MM;
        double maxLeft = MAX_LEFT_MARGIN_MM * TWENTIETHS_PER_MM;
        double minRight = MIN_RIGHT_MARGIN_MM * TWENTIETHS_PER_MM;
        double maxRight = MAX_RIGHT_MARGIN_MM * TWENTIETHS_PER_MM;

        if (isLandscapeOrientation(sectPr)) {
            return Math.abs(left - right) <= EPSILON
                    && Math.abs(left - topBottom) <= EPSILON
                    && isInRange(top, minLeft, maxLeft)
                    && isInRange(bottom, minRight, maxRight);
        }
        return Math.abs(top - topBottom) <= EPSILON
                && Math.abs(bottom - topBottom) <= EPSILON
                && isInRange(left, minLeft, maxLeft)
                && isInRange(right, minRight, maxRight);
    }

    private boolean isInRange(double value, double min, double max) {
        return !(value > max && value - max > EPSILON) && !(value < min && min - value > EPSILON);
    }

    private boolean isLandscapeOrientation(CTSectPr sectPr) {
        if (sectPr != null && sectPr.getPgSz() != null) {
            CTPageSz pgSz = sectPr.getPgSz();
            int width = ((Number) pgSz.getW()).intValue();
            int height = ((Number) pgSz.getH()).intValue();
            return width > height;
        }
        return false;
    }

    // Допоміжний клас для результату виявлення нової секції
    private static class SectionDetectionResult {
        private final boolean newSection;
        private final String sectionReason;

        private SectionDetectionResult(boolean newSection, String sectionReason) {
            this.newSection = newSection;
            this.sectionReason = sectionReason;
        }

        public static SectionDetectionResult newSection(String reason) {
            return new SectionDetectionResult(true, reason);
        }

        public static SectionDetectionResult notASection() {
            return new SectionDetectionResult(false, "");
        }

        public boolean isNewSection() { return newSection; }
        public String getSectionReason() { return sectionReason; }
    }
}