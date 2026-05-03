from __future__ import annotations

import argparse
import re
import sys
from datetime import datetime
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
SRC_PATH = PROJECT_ROOT / "src"
DEFAULT_INPUT_DIR = PROJECT_ROOT / "data"
DEFAULT_OUTPUT_DIR = PROJECT_ROOT / "output"
SUPPORTED_INPUT_EXTENSIONS = {".xlsx", ".xlsm"}
GENERATED_REPORT_PATTERN = re.compile(
    r"^relatorio_vendas_\d{8}_\d{6}(?:_\d{6})?\.xlsx$",
    re.IGNORECASE,
)

if str(SRC_PATH) not in sys.path:
    sys.path.insert(0, str(SRC_PATH))


def import_automation():
    try:
        from rpa_sales_report import SalesReportAutomation
    except ModuleNotFoundError as exc:
        missing_module = exc.name or "dependencia desconhecida"

        if missing_module == "rpa_sales_report":
            print(
                "Modulo principal do projeto nao encontrado: rpa_sales_report.",
                file=sys.stderr,
            )
            print(
                "Verifique se a pasta src/rpa_sales_report com o arquivo __init__.py existe.",
                file=sys.stderr,
            )
            raise SystemExit(1) from exc

        known_dependencies = {"pandas", "openpyxl", "numpy", "dateutil", "et_xmlfile", "six", "tzdata"}

        if missing_module in known_dependencies:
            print(
                f"Dependencia ausente: {missing_module}.",
                file=sys.stderr,
            )
            print(
                "Crie um ambiente virtual local e instale os requisitos antes de executar o robo:",
                file=sys.stderr,
            )
            print(r"  python -m venv .venv", file=sys.stderr)
            print(r"  .venv\Scripts\Activate.ps1", file=sys.stderr)
            print(r"  python -m pip install -r requirements.txt", file=sys.stderr)
            print(r"  python run.py --latest", file=sys.stderr)
            raise SystemExit(1) from exc
        raise

    return SalesReportAutomation


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Gera um relatorio gerencial em Excel a partir de uma planilha de vendas."
    )
    input_group = parser.add_mutually_exclusive_group()
    input_group.add_argument(
        "--input",
        type=Path,
        help="Caminho para uma planilha especifica de entrada.",
    )
    input_group.add_argument(
        "--latest",
        action="store_true",
        help="Usa automaticamente a planilha mais recente encontrada em --input-dir.",
    )
    parser.add_argument(
        "--input-dir",
        type=Path,
        default=DEFAULT_INPUT_DIR,
        help="Diretorio onde o robo procura planilhas quando --input nao for informado.",
    )
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=DEFAULT_OUTPUT_DIR,
        help="Diretorio onde relatorio e log serao salvos.",
    )
    parser.add_argument(
        "--artifact-dir",
        dest="output_dir",
        type=Path,
        help=argparse.SUPPRESS,
    )
    return parser


def find_input_files(input_dir: Path) -> list[Path]:
    if not input_dir.exists() or not input_dir.is_dir():
        return []

    input_files = []
    for file_path in input_dir.iterdir():
        if not file_path.is_file():
            continue
        if file_path.name.startswith("~$"):
            continue
        if file_path.suffix.lower() not in SUPPORTED_INPUT_EXTENSIONS:
            continue
        if GENERATED_REPORT_PATTERN.match(file_path.name):
            continue
        input_files.append(file_path)

    return sorted(input_files, key=lambda path: path.name.lower())


def get_most_recent_file(input_files: list[Path]) -> Path:
    return max(input_files, key=lambda path: (path.stat().st_mtime, path.name.lower()))


def format_timestamp(file_path: Path) -> str:
    modified_at = datetime.fromtimestamp(file_path.stat().st_mtime)
    return modified_at.strftime("%d/%m/%Y %H:%M:%S")


def validate_input_file(file_path: Path, parser: argparse.ArgumentParser) -> Path:
    file_path = file_path.resolve()

    if not file_path.exists():
        parser.error(f"arquivo de entrada nao encontrado: {file_path}")

    if not file_path.is_file():
        parser.error(f"o caminho informado nao e um arquivo: {file_path}")

    if file_path.name.startswith("~$"):
        parser.error("arquivos temporarios do Excel nao podem ser usados como entrada.")

    if file_path.suffix.lower() not in SUPPORTED_INPUT_EXTENSIONS:
        supported_extensions = ", ".join(sorted(SUPPORTED_INPUT_EXTENSIONS))
        parser.error(
            f"extensao nao suportada: {file_path.suffix}. "
            f"Use uma das extensoes: {supported_extensions}"
        )

    if GENERATED_REPORT_PATTERN.match(file_path.name):
        parser.error("o arquivo informado parece ser um relatorio gerado pelo robo.")

    return file_path


def prompt_for_input_file(input_files: list[Path], input_dir: Path) -> Path:
    most_recent_file = get_most_recent_file(input_files)

    print(f"Nenhum --input informado. Planilhas encontradas em: {input_dir.resolve()}")
    for index, file_path in enumerate(input_files, start=1):
        print(f"  {index}. {file_path.name} (alterado em {format_timestamp(file_path)})")
    print(f"  R. Usar a planilha mais recente ({most_recent_file.name})")
    print("  Q. Cancelar a execucao")

    while True:
        choice = input("Escolha uma opcao: ").strip()
        normalized_choice = choice.lower()

        if normalized_choice == "r":
            selected_file = most_recent_file.resolve()
            print(f"Usando a planilha mais recente: {selected_file}")
            return selected_file

        if normalized_choice == "q":
            raise SystemExit(0)

        if choice.isdigit():
            selected_index = int(choice)
            if 1 <= selected_index <= len(input_files):
                selected_file = input_files[selected_index - 1].resolve()
                print(f"Usando a planilha selecionada: {selected_file}")
                return selected_file

        print("Opcao invalida. Informe um numero da lista, R para a mais recente ou Q para sair.")


def resolve_input_path(
    input_argument: Path | None,
    input_dir: Path,
    use_latest: bool,
    parser: argparse.ArgumentParser,
) -> Path:
    if input_argument:
        return validate_input_file(input_argument, parser)

    input_files = find_input_files(input_dir)
    if not input_files:
        parser.error(
            f"nenhuma planilha de entrada foi encontrada em {input_dir.resolve()}. "
            "Use --input para informar um arquivo especifico ou --input-dir para apontar outra pasta."
        )

    if use_latest:
        most_recent_file = validate_input_file(get_most_recent_file(input_files), parser)
        print(f"Usando automaticamente a planilha mais recente: {most_recent_file}")
        return most_recent_file

    if not sys.stdin.isatty():
        parser.error(
            "nenhum --input foi informado e a execucao nao esta em modo interativo. "
            "Use --input para um arquivo especifico ou --latest para a planilha mais recente."
        )

    return validate_input_file(prompt_for_input_file(input_files, input_dir), parser)


def main() -> int:
    parser = build_parser()
    args = parser.parse_args()

    SalesReportAutomation = import_automation()
    automation = SalesReportAutomation()
    output_dir = args.output_dir
    input_dir = args.input_dir
    input_path = resolve_input_path(
        input_argument=args.input,
        input_dir=input_dir,
        use_latest=args.latest,
        parser=parser,
    )
    result = automation.run(
        input_path=input_path,
        output_dir=output_dir,
        log_dir=output_dir,
    )

    print(f"Relatorio gerado com sucesso: {result.report_path}")
    print(f"Log salvo em: {result.log_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
