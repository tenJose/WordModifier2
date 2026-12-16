from importlib import import_module


_EXPORTS = {
    "FileManager": (".FileManager", "FileManager"),
    "MyApp": (".MyApp", None),
    "DataProcess": (".DataProcess", "DataProcess"),
    "TableSelector": (".TableSelector", "TableSelector"),
    "SheetSelector": (".TableSelector", "SheetSelector"),
    "LanguageManager": (".LanguageManager", "LanguageManager"),
    "PdfManager": (".pdf", "PdfManager"),
    "PdfWindow": (".pdf", "PdfWindow"),
    "DataImportError": (".data_import", "DataImportError"),
    "ImportResult": (".data_import", "ImportResult"),
    "TableCandidate": (".data_import", "TableCandidate"),
    "inspect_data_source": (".data_import", "inspect_data_source"),
    "list_excel_sheets": (".data_import", "list_excel_sheets"),
    "read_table": (".data_import", "read_table"),
}

__all__ = list(_EXPORTS)


def __getattr__(name):
    try:
        module_name, attribute = _EXPORTS[name]
    except KeyError as error:
        raise AttributeError(f"module 'Util' has no attribute {name!r}") from error
    module = import_module(module_name, __name__)
    value = module if attribute is None else getattr(module, attribute)
    globals()[name] = value
    return value


def __dir__():
    return sorted(set(globals()) | set(__all__))
