class DataImportError(Exception):
    message_key = "data_import_failed"

    def __init__(self, detail):
        self.detail = str(detail)
        super().__init__(self.detail)


class UnsupportedDataFormatError(DataImportError):
    message_key = "unsupported_data_format"


class CsvReadError(DataImportError):
    message_key = "csv_read_failed"


class ExcelReadError(DataImportError):
    message_key = "excel_read_failed"


class JsonReadError(DataImportError):
    message_key = "json_read_failed"


class WordReadError(DataImportError):
    message_key = "word_read_failed"


class WordConversionError(DataImportError):
    message_key = "word_conversion_failed"


class SpssReadError(DataImportError):
    message_key = "spss_read_failed"
