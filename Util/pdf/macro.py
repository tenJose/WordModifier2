from __future__ import annotations

import json
import os
import re
import shutil
import tempfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Callable, Optional

from .PdfManager import PdfManager
from . import pdf_ops

MACRO_SCHEMA_VERSION = 1
INPUT_PREFIX = "$input:"
OUTPUT_PREFIX = "$output:"
MACRO_FILE_EXTENSION = ".dockgen-macro.json"

SUPPORTED_MACRO_OPS = {
    "to_pdf", "images_to_pdf", "merge", "extract", "delete", "reorder",
    "rotate", "add_blank"
}


class MacroError(RuntimeError):
    pass


@dataclass
class MacroInput:
    input_id: str
    label: str
    extensions: list[str]
    description: str = ""

    def accepts(self, file_path: str) -> bool:
        return Path(file_path).suffix.lower() in {
            extension.lower() for extension in self.extensions
        }


@dataclass
class MacroStep:
    op: str
    source: str
    params: dict = field(default_factory=dict)
    output_id: str = ""
    label: str = ""


@dataclass
class PdfMacro:
    macro_id: str
    name: str
    description: str
    inputs: list[MacroInput]
    steps: list[MacroStep]
    final_output_id: str
    default_output_name: str = "resultado.pdf"
    schema_version: int = MACRO_SCHEMA_VERSION
    builtin: bool = False

    def validate(self) -> None:
        if self.schema_version != MACRO_SCHEMA_VERSION:
            raise MacroError(
                f"Version de macro no soportada: {self.schema_version}"
            )
        if not self.macro_id or not self.name:
            raise MacroError("La macro necesita id y nombre")
        if not self.inputs:
            raise MacroError("La macro necesita al menos una entrada")
        if not self.steps:
            raise MacroError("La macro necesita al menos un paso")

        input_ids = [macro_input.input_id for macro_input in self.inputs]
        if len(input_ids) != len(set(input_ids)):
            raise MacroError("La macro contiene entradas duplicadas")

        output_ids: set[str] = set()
        for step in self.steps:
            if step.op not in SUPPORTED_MACRO_OPS:
                raise MacroError(f"Operacion de macro desconocida: {step.op}")
            if not step.output_id:
                raise MacroError("Todos los pasos necesitan output_id")
            if step.output_id in output_ids:
                raise MacroError(f"output_id duplicado: {step.output_id}")
            self._validate_reference(step.source, set(input_ids), output_ids)
            self._validate_param_references(step.params, set(input_ids), output_ids)
            output_ids.add(step.output_id)

        if self.final_output_id != self.steps[-1].output_id:
            raise MacroError("La salida final debe pertenecer al ultimo paso")

    @classmethod
    def _validate_param_references(
        cls, value, input_ids: set[str], output_ids: set[str]
    ) -> None:
        if isinstance(value, str):
            if value.startswith((INPUT_PREFIX, OUTPUT_PREFIX)):
                cls._validate_reference(value, input_ids, output_ids)
        elif isinstance(value, list):
            for item in value:
                cls._validate_param_references(item, input_ids, output_ids)
        elif isinstance(value, dict):
            for item in value.values():
                cls._validate_param_references(item, input_ids, output_ids)

    @staticmethod
    def _validate_reference(
        reference: str, input_ids: set[str], output_ids: set[str]
    ) -> None:
        if reference.startswith(INPUT_PREFIX):
            input_id = reference[len(INPUT_PREFIX):]
            if input_id not in input_ids:
                raise MacroError(f"Entrada desconocida: {input_id}")
        elif reference.startswith(OUTPUT_PREFIX):
            output_id = reference[len(OUTPUT_PREFIX):]
            if output_id not in output_ids:
                raise MacroError(
                    f"Salida no disponible antes de usarla: {output_id}"
                )
        else:
            raise MacroError(f"Referencia invalida: {reference}")

    def to_dict(self) -> dict:
        data = asdict(self)
        data.pop("builtin", None)
        return data

    @classmethod
    def from_dict(cls, data: dict) -> "PdfMacro":
        try:
            macro = cls(
                macro_id=data["macro_id"],
                name=data["name"],
                description=data.get("description", ""),
                inputs=[MacroInput(**item) for item in data["inputs"]],
                steps=[MacroStep(**item) for item in data["steps"]],
                final_output_id=data["final_output_id"],
                default_output_name=data.get("default_output_name", "resultado.pdf"),
                schema_version=data.get("schema_version", 0),
            )
        except (KeyError, TypeError) as error:
            raise MacroError(f"Archivo de macro invalido: {error}") from error
        macro.validate()
        return macro


@dataclass
class ExecutedPdfStep:
    op: str
    source: str
    params: dict
    output_path: str


def input_ref(input_id: str) -> str:
    return f"{INPUT_PREFIX}{input_id}"


def output_ref(output_id: str) -> str:
    return f"{OUTPUT_PREFIX}{output_id}"


def monthly_report_macro() -> PdfMacro:
    image_extensions = sorted(pdf_ops.IMAGE_EXTENSIONS)
    macro = PdfMacro(
        macro_id="informe_mensual",
        name="Informe mensual",
        description=(
            "Reemplaza la primera pagina de un informe Word o PDF por una "
            "portada entregada como imagen o PDF."
        ),
        inputs=[
            MacroInput(
                "portada",
                "Portada",
                [".pdf", *image_extensions],
                "Imagen o PDF que se usara como primera pagina.",
            ),
            MacroInput(
                "informe",
                "Informe",
                [".doc", ".docx", ".pdf"],
                "Documento Word o PDF cuyo contenido se conservara.",
            ),
        ],
        steps=[
            MacroStep(
                "to_pdf", input_ref("portada"), output_id="portada_pdf",
                label="Preparar portada",
            ),
            MacroStep(
                "extract", output_ref("portada_pdf"), {"pages": [0]},
                "portada_primera", "Tomar primera pagina de portada",
            ),
            MacroStep(
                "to_pdf", input_ref("informe"), output_id="informe_pdf",
                label="Convertir informe",
            ),
            MacroStep(
                "delete", output_ref("informe_pdf"), {"pages": [0]},
                "cuerpo_informe", "Quitar portada anterior",
            ),
            MacroStep(
                "merge",
                output_ref("portada_primera"),
                {"extra_files": [output_ref("cuerpo_informe")]},
                "informe_final",
                "Unir portada e informe",
            ),
        ],
        final_output_id="informe_final",
        default_output_name="informe_mensual.pdf",
        builtin=True,
    )
    macro.validate()
    return macro


class MacroRunner:
    def __init__(
        self, manager: Optional[PdfManager] = None, work_dir: Optional[str] = None
    ):
        self.manager = manager or PdfManager()
        self._work_dir = work_dir
        self._owned_work_dir: Optional[str] = None

    def run(
        self,
        macro: PdfMacro,
        input_files: dict[str, str],
        final_output: str,
        progress: Optional[Callable[[int, int, MacroStep], None]] = None,
    ) -> tuple[str, list[str]]:
        macro.validate()
        self._validate_inputs(macro, input_files)
        work_dir = self._prepare_work_dir()
        outputs: dict[str, str] = {}
        produced: list[str] = []

        for index, step in enumerate(macro.steps):
            source = self._resolve_value(step.source, input_files, outputs)
            params = self._resolve_value(step.params, input_files, outputs)
            is_final = step.output_id == macro.final_output_id
            if progress is not None:
                progress(index + 1, len(macro.steps), step)

            if step.op == "to_pdf":
                result = self._to_pdf(
                    source, work_dir, final_output if is_final else None,
                    step.output_id,
                )
            else:
                destination = final_output if is_final else os.path.join(
                    work_dir, f"{index + 1:02d}_{step.output_id}.pdf"
                )
                result = self.manager.execute_step(
                    step.op,
                    source,
                    params,
                    os.path.dirname(destination) or ".",
                    output_name=os.path.basename(destination),
                )
            outputs[step.output_id] = result
            produced.append(result)

        return outputs[macro.final_output_id], produced

    def cleanup(self) -> None:
        if self._owned_work_dir and os.path.isdir(self._owned_work_dir):
            shutil.rmtree(self._owned_work_dir, ignore_errors=True)
        self._owned_work_dir = None

    def _prepare_work_dir(self) -> str:
        if self._work_dir:
            os.makedirs(self._work_dir, exist_ok=True)
            return self._work_dir
        if self._owned_work_dir is None:
            self._owned_work_dir = tempfile.mkdtemp(prefix="dockgen_macro_")
        return self._owned_work_dir

    def _validate_inputs(
        self, macro: PdfMacro, input_files: dict[str, str]
    ) -> None:
        expected_ids = {macro_input.input_id for macro_input in macro.inputs}
        missing = expected_ids - set(input_files)
        if missing:
            raise MacroError(f"Faltan entradas: {', '.join(sorted(missing))}")
        for macro_input in macro.inputs:
            file_path = input_files[macro_input.input_id]
            if not os.path.isfile(file_path):
                raise MacroError(f"Archivo no encontrado: {file_path}")
            if not macro_input.accepts(file_path):
                allowed = ", ".join(macro_input.extensions)
                raise MacroError(
                    f"{macro_input.label} no admite este formato. Permitidos: {allowed}"
                )

    def _to_pdf(
        self, source: str, work_dir: str, final_output: Optional[str],
        output_id: str,
    ) -> str:
        extension = Path(source).suffix.lower()
        if extension == ".pdf":
            if final_output is None:
                return source
            os.makedirs(os.path.dirname(os.path.abspath(final_output)) or ".", exist_ok=True)
            destination = pdf_ops._dedupe(final_output)
            shutil.copy2(source, destination)
            return destination
        if extension not in pdf_ops.IMAGE_EXTENSIONS | pdf_ops.WORD_EXTENSIONS:
            raise MacroError(
                f"No se puede preparar '{extension or '(sin extension)'}' como PDF"
            )
        destination = final_output or os.path.join(work_dir, f"{output_id}.pdf")
        return self.manager.execute_step(
            "convert",
            source,
            {},
            os.path.dirname(destination) or ".",
            output_name=os.path.basename(destination),
        )

    @classmethod
    def _resolve_value(cls, value, inputs: dict[str, str], outputs: dict[str, str]):
        if isinstance(value, str):
            if value.startswith(INPUT_PREFIX):
                return inputs[value[len(INPUT_PREFIX):]]
            if value.startswith(OUTPUT_PREFIX):
                output_id = value[len(OUTPUT_PREFIX):]
                if output_id not in outputs:
                    raise MacroError(f"Salida aun no disponible: {output_id}")
                return outputs[output_id]
            return value
        if isinstance(value, list):
            return [cls._resolve_value(item, inputs, outputs) for item in value]
        if isinstance(value, dict):
            return {
                key: cls._resolve_value(item, inputs, outputs)
                for key, item in value.items()
            }
        return value


class MacroRecorder:
    @classmethod
    def from_executions(
        cls, name: str, executions: list[ExecutedPdfStep]
    ) -> PdfMacro:
        if not executions:
            raise MacroError("No hay pasos ejecutados para grabar")
        macro_id = cls._slug(name) or "macro"
        inputs: list[MacroInput] = []
        input_by_path: dict[str, str] = {}
        output_by_path: dict[str, str] = {}
        steps: list[MacroStep] = []

        def reference_for(file_path: str) -> str:
            normalized = os.path.normcase(os.path.abspath(file_path))
            if normalized in output_by_path:
                return output_ref(output_by_path[normalized])
            if normalized not in input_by_path:
                input_id = cls._unique_input_id(file_path, {
                    macro_input.input_id for macro_input in inputs
                })
                input_by_path[normalized] = input_id
                inputs.append(cls._input_from_path(input_id, file_path))
            return input_ref(input_by_path[normalized])

        for index, execution in enumerate(executions):
            output_id = f"paso_{index + 1}_{cls._slug(execution.op)}"
            params = cls._replace_file_references(
                execution.params, reference_for
            )
            steps.append(MacroStep(
                "to_pdf" if execution.op == "convert" else execution.op,
                reference_for(execution.source),
                params,
                output_id,
                execution.op,
            ))
            normalized_output = os.path.normcase(
                os.path.abspath(execution.output_path)
            )
            output_by_path[normalized_output] = output_id

        macro = PdfMacro(
            macro_id=macro_id,
            name=name.strip(),
            description="Macro grabada desde el historial de PDF Tools.",
            inputs=inputs,
            steps=steps,
            final_output_id=steps[-1].output_id,
            default_output_name=f"{macro_id}.pdf",
        )
        macro.validate()
        return macro

    @classmethod
    def _replace_file_references(cls, value, resolver):
        if isinstance(value, list):
            return [
                resolver(item) if isinstance(item, str) and os.path.isabs(item)
                else cls._replace_file_references(item, resolver)
                for item in value
            ]
        if isinstance(value, dict):
            return {
                key: cls._replace_file_references(item, resolver)
                for key, item in value.items()
            }
        return value

    @classmethod
    def _unique_input_id(cls, file_path: str, existing: set[str]) -> str:
        base = cls._slug(Path(file_path).stem) or "archivo"
        candidate = base
        suffix = 2
        while candidate in existing:
            candidate = f"{base}_{suffix}"
            suffix += 1
        return candidate

    @staticmethod
    def _input_from_path(input_id: str, file_path: str) -> MacroInput:
        extension = Path(file_path).suffix.lower()
        if extension in pdf_ops.WORD_EXTENSIONS:
            extensions = sorted(pdf_ops.WORD_EXTENSIONS)
        elif extension in pdf_ops.IMAGE_EXTENSIONS:
            extensions = sorted(pdf_ops.IMAGE_EXTENSIONS)
        else:
            extensions = [extension]
        return MacroInput(
            input_id,
            Path(file_path).stem.replace("_", " ").title(),
            extensions,
        )

    @staticmethod
    def _slug(value: str) -> str:
        value = value.strip().lower()
        value = re.sub(r"[^a-z0-9áéíóúñ]+", "_", value)
        return value.strip("_")


class MacroStore:
    def __init__(self, directory: Optional[str] = None):
        self.directory = Path(directory or self.default_directory())
        self._builtins = {
            macro.macro_id: macro for macro in [monthly_report_macro()]
        }

    @staticmethod
    def default_directory() -> str:
        base = os.environ.get("APPDATA")
        if not base:
            base = os.environ.get(
                "XDG_DATA_HOME", str(Path.home() / ".local" / "share")
            )
        return str(Path(base) / "DockGen" / "macros")

    def list_macros(self) -> list[PdfMacro]:
        macros = list(self._builtins.values())
        if self.directory.is_dir():
            for file_path in sorted(self.directory.glob(f"*{MACRO_FILE_EXTENSION}")):
                try:
                    macro = self.load_file(file_path)
                except (OSError, json.JSONDecodeError, MacroError):
                    continue
                if macro.macro_id not in self._builtins:
                    macros.append(macro)
        return macros

    def save(self, macro: PdfMacro) -> str:
        macro.validate()
        if macro.macro_id in self._builtins:
            raise MacroError("No se puede reemplazar una macro incluida")
        self.directory.mkdir(parents=True, exist_ok=True)
        destination = self.directory / f"{macro.macro_id}{MACRO_FILE_EXTENSION}"
        if destination.exists():
            raise MacroError(
                "Ya existe una macro con ese nombre. Usa un nombre diferente."
            )
        self._write_json(macro, destination)
        return str(destination)

    def delete(self, macro_id: str) -> None:
        if macro_id in self._builtins:
            raise MacroError("No se puede eliminar una macro incluida")
        file_path = self.directory / f"{macro_id}{MACRO_FILE_EXTENSION}"
        if file_path.exists():
            file_path.unlink()

    def export(self, macro: PdfMacro, destination: str) -> str:
        macro.validate()
        destination_path = Path(destination)
        if not str(destination_path).lower().endswith(MACRO_FILE_EXTENSION):
            destination_path = Path(f"{destination_path}{MACRO_FILE_EXTENSION}")
        destination_path.parent.mkdir(parents=True, exist_ok=True)
        self._write_json(macro, destination_path)
        return str(destination_path)

    def import_file(self, source: str) -> PdfMacro:
        macro = self.load_file(source)
        if macro.macro_id in self._builtins or any(
            existing.macro_id == macro.macro_id
            for existing in self.list_macros()
        ):
            base = macro.macro_id
            suffix = 2
            existing_ids = {item.macro_id for item in self.list_macros()}
            while f"{base}_{suffix}" in existing_ids:
                suffix += 1
            macro.macro_id = f"{base}_{suffix}"
            macro.name = f"{macro.name} ({suffix})"
        self.save(macro)
        return macro

    @staticmethod
    def load_file(file_path: str | Path) -> PdfMacro:
        with open(file_path, "r", encoding="utf-8") as file:
            return PdfMacro.from_dict(json.load(file))

    @staticmethod
    def _write_json(macro: PdfMacro, destination: Path) -> None:
        temp_path = destination.with_suffix(destination.suffix + ".tmp")
        try:
            with open(temp_path, "w", encoding="utf-8") as file:
                json.dump(
                    macro.to_dict(), file, ensure_ascii=False, indent=2
                )
                file.write("\n")
            os.replace(temp_path, destination)
        finally:
            if temp_path.exists():
                temp_path.unlink()
