package csit.semit.semitchecker.serviceenums;

import lombok.Getter;

@Getter
public enum HeadingRegexes {
    HEADING_PATTERN("^(?!.*\\.$)([1-9]\\d*(\\.[1-9]\\d*){0,3})\\s.+"),
    PERIOD_AFTER_NUMBER_PATTERN("^((\\d+\\.)+)\\s.+"),
    PERIOD_AFTER_LAST_WORD_PATTERN("^.+\\.+$");

    private final String regex;

    HeadingRegexes(String regex) {
        this.regex = regex;
    }
}
