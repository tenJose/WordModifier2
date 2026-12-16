"""Motor de secuencias (MVP en cadena fija).

Un SequenceRunner mantiene una lista ordenada de PdfStep. Cada paso produce un
PDF intermedio referenciable mediante su `output_id`. Un paso puede consumir:
  - un archivo externo (`source` path),
  - la salida del paso inmediatamente anterior (`source` = SequenceRunner.PREV),
  - o una salida de cualquier paso previo (`source` = "<output_id>").

El resultado de `run()` es la ruta del PDF final y la lista de paths intermedios.
"""
from __future__ import annotations

import os
import shutil
import tempfile
from dataclasses import dataclass, field
from typing import Optional

from . import pdf_ops

PREV = "$prev"


@dataclass
class PdfStep:
    op: str
    source: str = PREV
    params: dict = field(default_factory=dict)
    output_id: Optional[str] = None

    def label(self) -> str:
        snip = self._short_source()
        if self.op == "convert":
            return f"Convert  {snip} -> pdf"
        if self.op == "images_to_pdf":
            extra = self.params.get("extra_files", [])
            return f"Images   {snip} + {len(extra)} -> pdf"
        if self.op == "merge":
            extra = self.params.get("extra_files", [])
            extra_s = ", ".join(self._short(f) for f in extra) if extra else "(ninguno)"
            return f"Merge    {snip} + [{extra_s}]"
        if self.op == "extract":
            return f"Extract  {snip} pag={self.params.get('pages', [])}"
        if self.op == "delete":
            return f"Delete   {snip} pag={self.params.get('pages', [])}"
        if self.op == "reorder":
            return f"Reorder  {snip} -> {self.params.get('new_order', [])}"
        if self.op == "rotate":
            return f"Rotate   {snip} pag={self.params.get('pages', [])} {self.params.get('rotation', 0)}deg"
        if self.op == "add_blank":
            pos = self.params.get("position")
            pos_s = "final" if pos is None else pos
            return f"AddBlank {snip} @ {pos_s}"
        return f"{self.op} {snip}"

    def _short_source(self) -> str:
        return self._short(self.source)

    @staticmethod
    def _short(path: str) -> str:
        if path == PREV:
            return PREV
        return os.path.basename(path)


class SequenceError(RuntimeError):
    pass


class SequenceRunner:
    def __init__(self, work_dir: Optional[str] = None):
        self.steps: list[PdfStep] = []
        self._outputs: dict[str, str] = {}
        self._work_dir = work_dir or tempfile.mkdtemp(prefix="dockgen_seq_")
        self._owns_work_dir = work_dir is None
        self._step_counter = 0

    # ----- API de construccion -----
    def add(self, step: PdfStep) -> PdfStep:
        if not step.output_id:
            existing_ids = {existing.output_id for existing in self.steps}
            while True:
                self._step_counter += 1
                candidate = f"step{self._step_counter}"
                if candidate not in existing_ids:
                    step.output_id = candidate
                    break
        elif any(existing.output_id == step.output_id for existing in self.steps):
            raise SequenceError(f"output_id duplicado: {step.output_id}")
        self.steps.append(step)
        return step

    def remove(self, output_id: str) -> None:
        self.steps = [s for s in self.steps if s.output_id != output_id]

    def move(self, output_id: str, new_index: int) -> None:
        idx = next(
            (i for i, s in enumerate(self.steps) if s.output_id == output_id), None
        )
        if idx is None:
            return
        s = self.steps.pop(idx)
        new_index = max(0, min(new_index, len(self.steps)))
        self.steps.insert(new_index, s)

    def clear(self) -> None:
        self.steps.clear()
        self._outputs.clear()
        self._step_counter = 0

    # ----- Ejecucion -----
    def run(self, final_output: str) -> list[str]:
        """Ejecuta los pasos en orden y guarda el ultimo como final_output.

        Devuelve la lista de paths intermedios generados (incluye el final).
        Lanza SequenceError si un paso refiere a una salida inexistente.
        """
        if not self.steps:
            raise SequenceError("No hay pasos en la secuencia")

        os.makedirs(self._work_dir, exist_ok=True)
        self._outputs.clear()
        produced: list[str] = []

        for i, step in enumerate(self.steps):
            is_last = i == len(self.steps) - 1
            out_name = (
                os.path.basename(final_output)
                if is_last
                else f"{step.output_id}.pdf"
            )
            output_path = (
                final_output if is_last else os.path.join(self._work_dir, out_name)
            )

            try:
                resolved = self._run_step(step, output_path)
            except Exception as e:
                raise SequenceError(f"Fallo el paso {i + 1} ({step.op}): {e}") from e

            self._outputs[step.output_id] = resolved
            produced.append(resolved)

        # El ultimo paso puede no generar el destino esperado si su op no produce
        # archivo (no hay tal caso hoy). aseguramos nombre final:
        if produced and produced[-1] != final_output and os.path.exists(produced[-1]):
            shutil.move(produced[-1], final_output)
            produced[-1] = final_output
            self._outputs[self.steps[-1].output_id] = final_output

        return produced

    @property
    def outputs(self) -> dict[str, str]:
        return dict(self._outputs)

    def cleanup(self) -> None:
        if self._owns_work_dir and os.path.isdir(self._work_dir):
            shutil.rmtree(self._work_dir, ignore_errors=True)

    # ----- Internos -----
    def _resolve_source(self, source: str) -> str:
        if source == PREV:
            if not self._outputs:
                raise SequenceError(
                    "El primer paso no puede usar $prev como source"
                )
            return list(self._outputs.values())[-1]
        if source in self._outputs:
            return self._outputs[source]
        return source

    def _resolve_many(self, files: list[str]) -> list[str]:
        return [self._resolve_source(f) for f in files]

    def _run_step(self, step: PdfStep, output_path: str) -> str:
        src = self._resolve_source(step.source)

        if step.op == "convert":
            return pdf_ops.convert_to_pdf(
                src,
                os.path.dirname(output_path) or ".",
                output_name=os.path.basename(output_path),
            )

        if step.op == "images_to_pdf":
            extras = self._resolve_many(step.params.get("extra_files", []))
            return pdf_ops.images_to_pdf([src, *extras], output_path)

        if step.op == "merge":
            extras = self._resolve_many(step.params.get("extra_files", []))
            return pdf_ops.merge_pdfs([src, *extras], output_path)

        if step.op == "extract":
            pages = step.params.get("pages", [])
            return pdf_ops.extract_pages(src, pages, output_path)

        if step.op == "delete":
            pages = step.params.get("pages", [])
            return pdf_ops.delete_pages(src, pages, output_path)

        if step.op == "reorder":
            new_order = step.params.get("new_order", [])
            return pdf_ops.reorder_pages(src, new_order, output_path)

        if step.op == "rotate":
            return pdf_ops.rotate_pages(
                src,
                step.params.get("pages", []),
                step.params.get("rotation", 90),
                output_path,
            )

        if step.op == "add_blank":
            return pdf_ops.add_blank_page(
                src, output_path, step.params.get("position")
            )

        raise SequenceError(f"Operacion desconocida: {step.op}")
