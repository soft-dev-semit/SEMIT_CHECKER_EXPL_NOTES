package csit.semit.semitchecker.errorschecking.titlecheckutils;

import csit.semit.semitchecker.errorschecking.CheckParams;
import csit.semit.semitchecker.errorschecking.ErrorsList;
import csit.semit.semitchecker.errorschecking.ErrorsTitlesCheck;
import csit.semit.semitchecker.serviceenums.HeadingRegexes;
import csit.semit.semitchecker.serviceenums.StandardHeadings;
import org.apache.poi.xwpf.usermodel.XWPFDocument;
import org.apache.poi.xwpf.usermodel.XWPFParagraph;

import java.util.*;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

public class HeadingOrderChecker {
    // Допоміжний клас для зберігання інформації про заголовки
    record HeadingInfo(int index, String text, boolean isStandard, String number) {}

    public void checkHeadingOrder(XWPFDocument xwpfDocument, CheckParams checkParams, ErrorsList errorsList) {
        List<XWPFParagraph> paragraphs = xwpfDocument.getParagraphs();
        List<String> standards = List.of(StandardHeadings.getAllHeadingsLocalized(checkParams));
        int introIndex = -1;
        int conclusionsIndex = -1;
        List<HeadingInfo> headings = new ArrayList<>();

        // Збір інформації про всі заголовки
        for (int i = 0; i < paragraphs.size(); i++) {
            XWPFParagraph para = paragraphs.get(i);
            String text = para.getText().trim().toUpperCase();
            int level = ErrorsTitlesCheck.getHeadingLevel(para, checkParams);

            // Перевірка стандартних заголовків (з урахуванням ЗМІСТ без стилю Heading 1)
            if (ErrorsTitlesCheck.isStandardHeading(para, checkParams)) {
                if (text.equals(StandardHeadings.INTRODUCTION.getHeadingLocalized(checkParams).toUpperCase())) {
                    introIndex = i;
                } else if (text.equals(StandardHeadings.CONCLUSIONS.getHeadingLocalized(checkParams).toUpperCase())) {
                    conclusionsIndex = i;
                }
                headings.add(new HeadingInfo(i, text, true, null));
            } else if (level != 0) {
                Pattern pattern = Pattern.compile(HeadingRegexes.HEADING_PATTERN.getRegex());
                Matcher matcher = pattern.matcher(para.getText().trim());
                String number = null;
                if (matcher.find()) {
                    number = matcher.group(1); // Номер заголовка (наприклад, "1" або "1.1.1")
                }
                if (number != null) {
                    headings.add(new HeadingInfo(i, text, false, number));
                }
            }
        }

        // Перевірка порядку стандартних, нестандартних заголовків та їхнього перехрещення
        checkStandardHeadingOrder(headings, introIndex, conclusionsIndex, standards, errorsList, checkParams);
        checkNonStandardHeadingOrder(headings, introIndex, conclusionsIndex, errorsList);
        checkHeadingIntersection(headings, introIndex, conclusionsIndex, errorsList, checkParams);
    }

    private void checkStandardHeadingOrder(List<HeadingInfo> headings, int introIndex, int conclusionsIndex,
                                           List<String> standards, ErrorsList errorsList, CheckParams checkParams) {
        String contentHeading = StandardHeadings.CONTENTS.getHeadingLocalized(checkParams).toUpperCase();
        String appendixHeadingPrefix = StandardHeadings.APPENDIX.getHeadingLocalized(checkParams).toUpperCase();

        // Виключаємо ЗМІСТ і ДОДАТОК зі списку обов’язкових стандартних заголовків
        List<String> mandatoryStandards = standards.stream()
                .filter(h -> !h.toUpperCase().equals(contentHeading) && !h.toUpperCase().startsWith(appendixHeadingPrefix))
                .toList();

        // Збираємо знайдені стандартні заголовки в порядку їх появи
        List<String> foundStandards = headings.stream()
                .filter(HeadingInfo::isStandard)
                .map(h -> h.text().toUpperCase())
                .filter(h -> !h.equals(contentHeading) && !h.startsWith(appendixHeadingPrefix))
                .toList();

        // Перевірка порядку стандартних заголовків
        for (int i = 0; i < foundStandards.size(); i++) {
            if (!foundStandards.get(i).equals(mandatoryStandards.get(i))) {
                errorsList.addError(foundStandards.get(i), "errorStandardHeadingWrongPlace");
            }
        }

        // Перевірка додатків
        List<String> appendices = headings.stream()
                .filter(h -> h.isStandard() && h.text().startsWith(appendixHeadingPrefix))
                .map(HeadingInfo::text)
                .toList();

        for (int i = 0; i < appendices.size(); i++) {
            final int finalIndex = i;
            // Формуємо очікувану назву додатка залежно від локалізації
            String appendixLetter = checkParams.getLocaleDoc() == Locale.ENGLISH ?
                    String.valueOf((char) ('A' + finalIndex)) :
                    String.valueOf((char) ('А' + finalIndex));
            String expectedAppendix = (StandardHeadings.APPENDIX.getHeadingLocalized(checkParams) + " " + appendixLetter).toUpperCase();
            if (!appendices.get(finalIndex).equals(expectedAppendix)) {
                errorsList.addError(appendices.get(finalIndex), "errorAppendixWrongOrder");
            }
            HeadingInfo appendixHeading = headings.stream()
                    .filter(h -> h.text().equals(appendices.get(finalIndex)))
                    .findFirst()
                    .orElse(null);
            if (appendixHeading != null && conclusionsIndex != -1 && appendixHeading.index() < conclusionsIndex) {
                errorsList.addError(appendices.get(finalIndex), "errorAppendixBeforeConclusions");
            }
        }
    }

    private void checkNonStandardHeadingOrder(List<HeadingInfo> headings, int introIndex, int conclusionsIndex,
                                              ErrorsList errorsList) {
        List<HeadingInfo> nonStandardHeadings = headings.stream()
                .filter(h -> !h.isStandard() && h.number() != null)
                .sorted(Comparator.comparingInt(HeadingInfo::index))
                .toList();

        for (int i = 0; i < nonStandardHeadings.size(); i++) {
            HeadingInfo current = nonStandardHeadings.get(i);
            // Нестандартні заголовки мають бути між ВСТУП і ВИСНОВКИ
            if (introIndex != -1 && conclusionsIndex != -1 && (current.index() < introIndex || current.index() > conclusionsIndex)) {
                errorsList.addError(current.text(), "errorNonStandardHeadingOutsideIntroAndConclusions");
                continue;
            }

            // Перевірка послідовності номерів
            if (i > 0) {
                HeadingInfo previous = nonStandardHeadings.get(i - 1);
                if (!isValidHeadingSequence(previous.number(), current.number())) {
                    errorsList.addError(current.text(), "errorNonStandardHeadingWrongOrder");
                }
            }
        }
    }

    public static boolean isValidHeadingSequence(String prevNumber, String currNumber) {
        String[] prevParts = prevNumber.split("\\.");
        String[] currParts = currNumber.split("\\.");

        // Якщо поточний заголовок є прямим продовженням попереднього на тому ж рівні (наприклад, 2.1.1 -> 2.1.2)
        if (prevParts.length == currParts.length) {
            for (int i = 0; i < prevParts.length - 1; i++) {
                if (!prevParts[i].equals(currParts[i])) {
                    return false; // Префікс не збігається (наприклад, 2.1.1 -> 2.2.1)
                }
            }
            int prevLast = Integer.parseInt(prevParts[prevParts.length - 1]);
            int currLast = Integer.parseInt(currParts[currParts.length - 1]);
            return currLast == prevLast + 1; // Поточний номер має бути на 1 більшим
        }

        // Якщо поточний заголовок є підрівнем попереднього (наприклад, 2.1 -> 2.1.1 або 2 -> 2.1)
        if (currParts.length == prevParts.length + 1) {
            for (int i = 0; i < prevParts.length; i++) {
                if (!prevParts[i].equals(currParts[i])) {
                    return false; // Префікс не збігається
                }
            }
            return currParts[currParts.length - 1].equals("1"); // Новий підрівень має починатися з 1
        }

        // Якщо поточний заголовок є вищим рівнем або новим розділом (наприклад, 2.1.3 -> 2.2 або 2.3.3 -> 3 або 2.3.3.3 -> 3 або 2.3.3.3 -> 2.4)
        if (currParts.length < prevParts.length) {
            int numberOfFirstValuableDigits = currParts.length;

            // Перевіряємо, чи префікс коректний
            for (int i = 0; i < numberOfFirstValuableDigits - 1; i++) {
                if (!prevParts[i].equals(currParts[i])) {
                    return false; // Префікс не збігається
                }
            }

            int prevLast = Integer.parseInt(prevParts[numberOfFirstValuableDigits - 1]);
            int currLast = Integer.parseInt(currParts[numberOfFirstValuableDigits - 1]);
            return currLast == prevLast + 1; // Новий номер має бути на 1 більшим (наприклад, 2.3.3 -> 3)
        }

        return false; // Інші випадки некоректні
    }

    private void checkHeadingIntersection(List<HeadingInfo> headings, int introIndex, int conclusionsIndex,
                                          ErrorsList errorsList, CheckParams checkParams) {
        String contentHeading = StandardHeadings.CONTENTS.getHeadingLocalized(checkParams).toUpperCase();
        String appendixHeadingPrefix = StandardHeadings.APPENDIX.getHeadingLocalized(checkParams).toUpperCase();
        boolean inNonStandardSection = false;

        for (HeadingInfo heading : headings) {
            if (heading.isStandard()) {
                String text = heading.text();
                if (text.equals(StandardHeadings.INTRODUCTION.getHeadingLocalized(checkParams).toUpperCase())) {
                    inNonStandardSection = true;
                } else if (text.equals(StandardHeadings.CONCLUSIONS.getHeadingLocalized(checkParams).toUpperCase())) {
                    inNonStandardSection = false;
                } else if (inNonStandardSection && heading.index > introIndex && heading.index < conclusionsIndex) {
                    // Пропускаємо ЗМІСТ і ДОДАТОК
                    if (!text.equals(contentHeading) && !text.startsWith(appendixHeadingPrefix)) {
                        errorsList.addError(text, "errorStandardHeadingBetweenIntroAndConclusions");
                    }
                }
            } else if (heading.number() != null) {
                if (!inNonStandardSection && (introIndex != -1 && heading.index < introIndex) ||
                        (conclusionsIndex != -1 && heading.index > conclusionsIndex)) {
                    errorsList.addError(heading.text(), "errorNonStandardHeadingOutsideIntroAndConclusions");
                }
            }
        }
    }
}
