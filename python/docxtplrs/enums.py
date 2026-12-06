"""python-docx-style enumeration constants (plain ints).

The docxtplrs document model uses raw ints (and XML names) instead of
python-docx enum members, so these classes are simple namespaces of int
constants with the same names and values as their ``docx.enum`` counterparts.

Example::

    from docxtplrs.enums import WD_ALIGN_PARAGRAPH

    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
"""


class WD_ALIGN_PARAGRAPH:
    LEFT = 0
    CENTER = 1
    RIGHT = 2
    JUSTIFY = 3
    DISTRIBUTE = 4
    JUSTIFY_MED = 5
    JUSTIFY_HI = 7
    JUSTIFY_LOW = 8
    THAI_JUSTIFY = 9


class WD_UNDERLINE:
    NONE = 0
    SINGLE = 1
    WORDS = 2
    DOUBLE = 3
    DOTTED = 4
    THICK = 6
    DASH = 7
    DOT_DASH = 9
    DOT_DOT_DASH = 10
    WAVY = 11
    DOTTED_HEAVY = 20
    DASHED_HEAVY = 23
    DASH_DOT_HEAVY = 25
    DASH_DOT_DOT_HEAVY = 26
    WAVY_HEAVY = 39
    DASH_LONG = 39
    WAVY_DOUBLE = 43
    DASH_LONG_HEAVY = 55


class WD_COLOR_INDEX:
    AUTO = 0
    BLACK = 1
    BLUE = 2
    TURQUOISE = 3
    BRIGHT_GREEN = 4
    PINK = 5
    RED = 6
    YELLOW = 7
    WHITE = 8
    DARK_BLUE = 9
    TEAL = 10
    GREEN = 11
    VIOLET = 12
    DARK_RED = 13
    DARK_YELLOW = 14
    GRAY_50 = 15
    GRAY_25 = 16


class WD_TAB_ALIGNMENT:
    LEFT = 0
    CENTER = 1
    RIGHT = 2
    DECIMAL = 3
    BAR = 4
    LIST = 6
    CLEAR = 101


class WD_TAB_LEADER:
    SPACES = 0
    DOTS = 1
    DASHES = 2
    LINES = 3
    HEAVY = 4
    MIDDLE_DOT = 5


class WD_CELL_VERTICAL_ALIGNMENT:
    TOP = 0
    CENTER = 1
    BOTTOM = 3
    BOTH = 101


class WD_ROW_HEIGHT_RULE:
    AUTO = 0
    AT_LEAST = 1
    EXACTLY = 2


class WD_SECTION_START:
    CONTINUOUS = 0
    NEW_COLUMN = 1
    NEW_PAGE = 2
    EVEN_PAGE = 3
    ODD_PAGE = 4


class WD_TABLE_ALIGNMENT:
    LEFT = 0
    CENTER = 1
    RIGHT = 2


class WD_STYLE_TYPE:
    PARAGRAPH = 1
    CHARACTER = 2
    TABLE = 3
    LIST = 4


class WD_INLINE_SHAPE:
    NOT_IMPLEMENTED = -1
    PICTURE = 3
    LINKED_PICTURE = 4
    CHART = 12
    SMART_ART = 15


class WD_BREAK:
    LINE = 6
    PAGE = 7
    COLUMN = 8
    LINE_CLEAR_LEFT = 9
    LINE_CLEAR_RIGHT = 10
    LINE_CLEAR_ALL = 11


# python-docx alias
WD_BREAK_TYPE = WD_BREAK


class WD_LINE_SPACING:
    SINGLE = 0
    ONE_POINT_FIVE = 1
    DOUBLE = 2
    AT_LEAST = 3
    EXACTLY = 4
    MULTIPLE = 5


class WD_ORIENTATION:
    PORTRAIT = 0
    LANDSCAPE = 1


class MSO_COLOR_TYPE:
    RGB = 1
    THEME = 2
    AUTO = 101


class MSO_THEME_COLOR:
    NOT_THEME_COLOR = 0
    DARK_1 = 1
    TEXT_1 = 1
    LIGHT_1 = 2
    DARK_2 = 3
    TEXT_2 = 3
    LIGHT_2 = 4
    ACCENT_1 = 5
    ACCENT_2 = 6
    ACCENT_3 = 7
    ACCENT_4 = 8
    ACCENT_5 = 9
    ACCENT_6 = 10
    HYPERLINK = 11
    FOLLOWED_HYPERLINK = 12
    BACKGROUND_1 = 14
    BACKGROUND_2 = 16
