from __future__ import annotations

import logging
import re
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


REQUIRED_COLUMNS = (
    "data_venda",
    "vendedor",
    "produto",
    "quantidade",
    "preco_unitario",
)

COLUMN_ALIASES = {
    "data_venda": {"data", "data_da_venda", "dt_venda"},
    "vendedor": {"nome_vendedor", "representante", "consultor"},
    "produto": {"item", "nome_produto", "descricao_produto"},
    "quantidade": {"qtd", "qtde", "qtd_vendida", "quantidade_vendida"},
    "preco_unitario": {
        "preco",
        "valor_unitario",
        "vlr_unitario",
        "pre_o_unit_rio",
        "preco_unitario_rio",
    },
}


@dataclass
class ProcessingResult:
    cleaned_data: pd.DataFrame
    seller_ranking: pd.DataFrame
    product_ranking: pd.DataFrame
    monthly_sales: pd.DataFrame
    issues: pd.DataFrame
    summary: dict[str, Any]
    report_path: Path
    log_path: Path


class SalesReportAutomation:
    def __init__(self, required_columns: tuple[str, ...] = REQUIRED_COLUMNS) -> None:
        self.required_columns = required_columns
        self.logger = logging.getLogger("rpa_sales_report")
        self.logger.setLevel(logging.INFO)
        self.logger.propagate = False

    def run(self, input_path: Path, output_dir: Path, log_dir: Path) -> ProcessingResult:
        input_path = input_path.resolve()
        output_dir = output_dir.resolve()
        log_dir = log_dir.resolve()

        output_dir.mkdir(parents=True, exist_ok=True)
        log_dir.mkdir(parents=True, exist_ok=True)

        execution_id = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
        report_path = output_dir / f"relatorio_vendas_{execution_id}.xlsx"
        log_path = log_dir / f"execucao_{execution_id}.log"
        self._configure_logging(log_path)

        try:
            self.logger.info("Iniciando processamento do arquivo: %s", input_path)
            raw_data = self._read_sales_file(input_path)
            normalized_data = self._normalize_headers(raw_data)
            self._validate_required_columns(normalized_data)

            cleaned_data, issues, summary = self._prepare_sales_data(normalized_data, input_path.name)
            seller_ranking = self._build_seller_ranking(cleaned_data)
            product_ranking = self._build_product_ranking(cleaned_data)
            monthly_sales = self._build_monthly_sales(cleaned_data)

            self._generate_excel_report(
                cleaned_data=cleaned_data,
                seller_ranking=seller_ranking,
                product_ranking=product_ranking,
                monthly_sales=monthly_sales,
                issues=issues,
                summary=summary,
                report_path=report_path,
            )

            self.logger.info("Relatorio gerado com sucesso em: %s", report_path)
            return ProcessingResult(
                cleaned_data=cleaned_data,
                seller_ranking=seller_ranking,
                product_ranking=product_ranking,
                monthly_sales=monthly_sales,
                issues=issues,
                summary=summary,
                report_path=report_path,
                log_path=log_path,
            )
        except Exception:
            self.logger.exception("Falha durante a execucao da automacao.")
            raise
        finally:
            self._reset_logging()

    def _read_sales_file(self, input_path: Path) -> pd.DataFrame:
        if not input_path.exists():
            raise FileNotFoundError(f"Arquivo nao encontrado: {input_path}")

        workbook = pd.ExcelFile(input_path)
        selected_sheet = "Vendas" if "Vendas" in workbook.sheet_names else workbook.sheet_names[0]
        self.logger.info("Lendo aba de entrada: %s", selected_sheet)
        return pd.read_excel(input_path, sheet_name=selected_sheet)

    def _normalize_headers(self, data_frame: pd.DataFrame) -> pd.DataFrame:
        normalized = data_frame.copy()
        normalized.columns = [self._resolve_column_name(column) for column in normalized.columns]
        normalized = normalized.replace(r"^\s*$", pd.NA, regex=True)
        return normalized

    def _validate_required_columns(self, data_frame: pd.DataFrame) -> None:
        missing_columns = [column for column in self.required_columns if column not in data_frame.columns]
        if missing_columns:
            missing_list = ", ".join(missing_columns)
            raise ValueError(f"Colunas obrigatorias ausentes: {missing_list}")

        self.logger.info("Colunas obrigatorias validadas com sucesso.")

    def _prepare_sales_data(
        self, data_frame: pd.DataFrame, source_file_name: str
    ) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, Any]]:
        prepared = data_frame.copy()
        prepared.insert(0, "linha_origem", range(2, len(prepared) + 2))
        issue_records: list[dict[str, Any]] = []

        prepared["data_venda_original"] = prepared["data_venda"]
        prepared["data_venda"] = pd.to_datetime(prepared["data_venda"], errors="coerce", dayfirst=True)

        self._capture_invalid_date_issues(prepared, issue_records)
        self._treat_numeric_column(prepared, "quantidade", issue_records)
        self._treat_numeric_column(prepared, "preco_unitario", issue_records)
        self._capture_missing_text_issues(prepared, issue_records, "vendedor")
        self._capture_missing_text_issues(prepared, issue_records, "produto")
        self._capture_negative_value_issues(prepared, issue_records, "quantidade")
        self._capture_negative_value_issues(prepared, issue_records, "preco_unitario")

        invalid_rows = (
            prepared["data_venda"].isna()
            | prepared["vendedor"].isna()
            | prepared["produto"].isna()
            | (prepared["quantidade"] < 0)
            | (prepared["preco_unitario"] < 0)
        )

        valid_data = prepared.loc[~invalid_rows].copy()
        valid_data["vendedor"] = valid_data["vendedor"].astype(str).str.strip()
        valid_data["produto"] = valid_data["produto"].astype(str).str.strip()
        valid_data["faturamento"] = valid_data["quantidade"] * valid_data["preco_unitario"]
        valid_data["mes"] = valid_data["data_venda"].dt.to_period("M").dt.to_timestamp()
        valid_data["mes_referencia"] = valid_data["mes"].dt.strftime("%m/%Y")
        valid_data = valid_data.sort_values(by=["data_venda", "vendedor", "produto"]).reset_index(drop=True)

        issues = pd.DataFrame(issue_records)
        if issues.empty:
            issues = pd.DataFrame(
                columns=["linha_origem", "severidade", "coluna", "descricao", "valor_original"]
            )
        else:
            issues = issues.sort_values(by=["linha_origem", "severidade", "coluna"]).reset_index(drop=True)

        summary = {
            "arquivo_origem": source_file_name,
            "data_execucao": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
            "registros_lidos": int(len(prepared)),
            "registros_validos": int(len(valid_data)),
            "registros_removidos": int(invalid_rows.sum()),
            "ajustes_quantidade": int(
                ((issues["coluna"] == "quantidade") & (issues["severidade"] == "Ajuste")).sum()
            )
            if not issues.empty
            else 0,
            "ajustes_preco": int(
                ((issues["coluna"] == "preco_unitario") & (issues["severidade"] == "Ajuste")).sum()
            )
            if not issues.empty
            else 0,
            "faturamento_total": float(valid_data["faturamento"].sum()) if not valid_data.empty else 0.0,
            "ticket_medio": float(valid_data["faturamento"].mean()) if not valid_data.empty else 0.0,
        }

        self.logger.info("Registros lidos: %s", summary["registros_lidos"])
        self.logger.info("Registros validos: %s", summary["registros_validos"])
        self.logger.info("Registros removidos: %s", summary["registros_removidos"])
        self.logger.info("Faturamento total: %.2f", summary["faturamento_total"])
        return valid_data.drop(columns=["data_venda_original"]), issues, summary

    def _build_seller_ranking(self, cleaned_data: pd.DataFrame) -> pd.DataFrame:
        if cleaned_data.empty:
            return pd.DataFrame(
                columns=["Posicao", "Vendedor", "Faturamento Total", "Quantidade Vendida", "Total de Vendas"]
            )

        ranking = (
            cleaned_data.groupby("vendedor", dropna=False)
            .agg(
                faturamento_total=("faturamento", "sum"),
                quantidade_vendida=("quantidade", "sum"),
                total_vendas=("produto", "count"),
            )
            .sort_values(by="faturamento_total", ascending=False)
            .reset_index()
        )
        ranking.insert(0, "Posicao", range(1, len(ranking) + 1))
        return ranking.rename(
            columns={
                "vendedor": "Vendedor",
                "faturamento_total": "Faturamento Total",
                "quantidade_vendida": "Quantidade Vendida",
                "total_vendas": "Total de Vendas",
            }
        )

    def _build_product_ranking(self, cleaned_data: pd.DataFrame) -> pd.DataFrame:
        if cleaned_data.empty:
            return pd.DataFrame(
                columns=["Posicao", "Produto", "Faturamento Total", "Quantidade Vendida", "Total de Vendas"]
            )

        ranking = (
            cleaned_data.groupby("produto", dropna=False)
            .agg(
                faturamento_total=("faturamento", "sum"),
                quantidade_vendida=("quantidade", "sum"),
                total_vendas=("vendedor", "count"),
            )
            .sort_values(by="faturamento_total", ascending=False)
            .reset_index()
        )
        ranking.insert(0, "Posicao", range(1, len(ranking) + 1))
        return ranking.rename(
            columns={
                "produto": "Produto",
                "faturamento_total": "Faturamento Total",
                "quantidade_vendida": "Quantidade Vendida",
                "total_vendas": "Total de Vendas",
            }
        )

    def _build_monthly_sales(self, cleaned_data: pd.DataFrame) -> pd.DataFrame:
        if cleaned_data.empty:
            return pd.DataFrame(
                columns=["Mes", "Faturamento Total", "Quantidade Vendida", "Total de Vendas", "Ticket Medio"]
            )

        monthly = (
            cleaned_data.groupby("mes", dropna=False)
            .agg(
                faturamento_total=("faturamento", "sum"),
                quantidade_vendida=("quantidade", "sum"),
                total_vendas=("produto", "count"),
            )
            .sort_index()
            .reset_index()
        )
        monthly["Mes"] = monthly["mes"].dt.strftime("%m/%Y")
        monthly["Ticket Medio"] = monthly["faturamento_total"] / monthly["total_vendas"]
        monthly = monthly.rename(
            columns={
                "faturamento_total": "Faturamento Total",
                "quantidade_vendida": "Quantidade Vendida",
                "total_vendas": "Total de Vendas",
            }
        )
        return monthly[["Mes", "Faturamento Total", "Quantidade Vendida", "Total de Vendas", "Ticket Medio"]]

    def _generate_excel_report(
        self,
        cleaned_data: pd.DataFrame,
        seller_ranking: pd.DataFrame,
        product_ranking: pd.DataFrame,
        monthly_sales: pd.DataFrame,
        issues: pd.DataFrame,
        summary: dict[str, Any],
        report_path: Path,
    ) -> None:
        summary_sheet = self._build_summary_sheet(summary, seller_ranking, product_ranking)
        cleaned_export = self._build_cleaned_export(cleaned_data)
        issues_export = self._build_issues_export(issues)

        with pd.ExcelWriter(report_path, engine="openpyxl") as writer:
            summary_sheet.to_excel(writer, sheet_name="Resumo Executivo", index=False)
            cleaned_export.to_excel(writer, sheet_name="Dados Tratados", index=False)
            seller_ranking.to_excel(writer, sheet_name="Ranking Vendedores", index=False)
            product_ranking.to_excel(writer, sheet_name="Ranking Produtos", index=False)
            monthly_sales.to_excel(writer, sheet_name="Vendas por Mes", index=False)
            issues_export.to_excel(writer, sheet_name="Inconsistencias", index=False)

        workbook = load_workbook(report_path)
        self._style_workbook(workbook)
        workbook.save(report_path)

    def _build_summary_sheet(
        self,
        summary: dict[str, Any],
        seller_ranking: pd.DataFrame,
        product_ranking: pd.DataFrame,
    ) -> pd.DataFrame:
        top_seller = seller_ranking.iloc[0]["Vendedor"] if not seller_ranking.empty else "Sem dados"
        top_product = product_ranking.iloc[0]["Produto"] if not product_ranking.empty else "Sem dados"

        return pd.DataFrame(
            [
                {"Indicador": "Arquivo de origem", "Valor": summary["arquivo_origem"]},
                {"Indicador": "Data da execucao", "Valor": summary["data_execucao"]},
                {"Indicador": "Registros lidos", "Valor": summary["registros_lidos"]},
                {"Indicador": "Registros validos", "Valor": summary["registros_validos"]},
                {"Indicador": "Registros removidos", "Valor": summary["registros_removidos"]},
                {"Indicador": "Ajustes em quantidade", "Valor": summary["ajustes_quantidade"]},
                {"Indicador": "Ajustes em preco", "Valor": summary["ajustes_preco"]},
                {"Indicador": "Faturamento total", "Valor": summary["faturamento_total"]},
                {"Indicador": "Ticket medio", "Valor": summary["ticket_medio"]},
                {"Indicador": "Melhor vendedor", "Valor": top_seller},
                {"Indicador": "Produto lider", "Valor": top_product},
            ]
        )

    def _build_cleaned_export(self, cleaned_data: pd.DataFrame) -> pd.DataFrame:
        export_data = cleaned_data.copy()
        export_data = export_data.rename(
            columns={
                "linha_origem": "Linha Origem",
                "data_venda": "Data Venda",
                "vendedor": "Vendedor",
                "produto": "Produto",
                "quantidade": "Quantidade",
                "preco_unitario": "Preco Unitario",
                "faturamento": "Faturamento",
                "mes_referencia": "Mes Referencia",
            }
        )
        return export_data[
            [
                "Linha Origem",
                "Data Venda",
                "Vendedor",
                "Produto",
                "Quantidade",
                "Preco Unitario",
                "Faturamento",
                "Mes Referencia",
            ]
        ]

    def _build_issues_export(self, issues: pd.DataFrame) -> pd.DataFrame:
        export_data = issues.copy()
        return export_data.rename(
            columns={
                "linha_origem": "Linha Origem",
                "severidade": "Severidade",
                "coluna": "Coluna",
                "descricao": "Descricao",
                "valor_original": "Valor Original",
            }
        )

    def _style_workbook(self, workbook) -> None:
        currency_headers = {
            "Faturamento",
            "Faturamento Total",
            "Preco Unitario",
            "Ticket Medio",
        }
        integer_headers = {"Linha Origem", "Quantidade", "Quantidade Vendida", "Total de Vendas", "Posicao"}

        for worksheet in workbook.worksheets:
            self._style_header(worksheet)
            self._add_filters_and_freeze_panes(worksheet)
            self._format_cells(worksheet, currency_headers, integer_headers)
            self._auto_adjust_columns(worksheet)

        self._format_summary_sheet(workbook["Resumo Executivo"])
        self._add_charts(workbook)

    def _add_charts(self, workbook) -> None:
        summary_sheet = workbook["Resumo Executivo"]
        monthly_sheet = workbook["Vendas por Mes"]
        seller_sheet = workbook["Ranking Vendedores"]

        if monthly_sheet.max_row > 1:
            line_chart = LineChart()
            line_chart.title = "Faturamento por Mes"
            line_chart.y_axis.title = "Faturamento"
            line_chart.x_axis.title = "Mes"
            line_chart.style = 13
            data = Reference(monthly_sheet, min_col=2, max_col=2, min_row=1, max_row=monthly_sheet.max_row)
            categories = Reference(monthly_sheet, min_col=1, min_row=2, max_row=monthly_sheet.max_row)
            line_chart.add_data(data, titles_from_data=True)
            line_chart.set_categories(categories)
            line_chart.height = 8
            line_chart.width = 14
            summary_sheet.add_chart(line_chart, "D2")

        if seller_sheet.max_row > 1:
            top_limit = min(seller_sheet.max_row, 6)
            bar_chart = BarChart()
            bar_chart.title = "Top Vendedores"
            bar_chart.y_axis.title = "Vendedores"
            bar_chart.x_axis.title = "Faturamento"
            bar_chart.style = 10
            data = Reference(seller_sheet, min_col=3, max_col=3, min_row=1, max_row=top_limit)
            categories = Reference(seller_sheet, min_col=2, min_row=2, max_row=top_limit)
            bar_chart.add_data(data, titles_from_data=True)
            bar_chart.set_categories(categories)
            bar_chart.height = 8
            bar_chart.width = 14
            summary_sheet.add_chart(bar_chart, "L2")

    def _style_header(self, worksheet) -> None:
        header_fill = PatternFill("solid", fgColor="1F4E78")
        header_font = Font(color="FFFFFF", bold=True)
        thin_border = Border(
            left=Side(style="thin", color="D9E2F2"),
            right=Side(style="thin", color="D9E2F2"),
            top=Side(style="thin", color="D9E2F2"),
            bottom=Side(style="thin", color="D9E2F2"),
        )

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

    def _add_filters_and_freeze_panes(self, worksheet) -> None:
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions

    def _format_cells(self, worksheet, currency_headers: set[str], integer_headers: set[str]) -> None:
        header_lookup = {cell.column: cell.value for cell in worksheet[1]}

        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                header = header_lookup.get(cell.column)
                if header in currency_headers and isinstance(cell.value, (int, float)):
                    cell.number_format = 'R$ #,##0.00'
                elif header in integer_headers and isinstance(cell.value, (int, float)):
                    cell.number_format = "0"
                elif "Data" in str(header) and cell.value:
                    cell.number_format = "DD/MM/YYYY"
                cell.alignment = Alignment(vertical="center")

    def _auto_adjust_columns(self, worksheet) -> None:
        for column_cells in worksheet.columns:
            lengths = []
            for cell in column_cells:
                value = "" if cell.value is None else str(cell.value)
                lengths.append(len(value))
            max_length = max(lengths, default=10)
            adjusted_width = min(max(max_length + 2, 12), 28)
            worksheet.column_dimensions[get_column_letter(column_cells[0].column)].width = adjusted_width

    def _format_summary_sheet(self, worksheet) -> None:
        currency_indicators = {"Faturamento total", "Ticket medio"}
        integer_indicators = {
            "Registros lidos",
            "Registros validos",
            "Registros removidos",
            "Ajustes em quantidade",
            "Ajustes em preco",
        }

        for row_index in range(2, worksheet.max_row + 1):
            indicator = worksheet.cell(row=row_index, column=1).value
            value_cell = worksheet.cell(row=row_index, column=2)

            if indicator in currency_indicators and isinstance(value_cell.value, (int, float)):
                value_cell.number_format = 'R$ #,##0.00'
                value_cell.font = Font(bold=True)
            elif indicator in integer_indicators and isinstance(value_cell.value, (int, float)):
                value_cell.number_format = "0"

        worksheet.column_dimensions["A"].width = 24
        worksheet.column_dimensions["B"].width = 22

    def _treat_numeric_column(
        self,
        data_frame: pd.DataFrame,
        column_name: str,
        issue_records: list[dict[str, Any]],
    ) -> None:
        original_values = data_frame[column_name].copy()
        numeric_values = pd.to_numeric(data_frame[column_name], errors="coerce")
        missing_mask = numeric_values.isna()

        for index in data_frame.index[missing_mask]:
            issue_records.append(
                {
                    "linha_origem": int(data_frame.at[index, "linha_origem"]),
                    "severidade": "Ajuste",
                    "coluna": column_name,
                    "descricao": "Valor vazio ou invalido preenchido com 0.",
                    "valor_original": original_values.at[index],
                }
            )

        data_frame[column_name] = numeric_values.fillna(0)

    def _capture_missing_text_issues(
        self,
        data_frame: pd.DataFrame,
        issue_records: list[dict[str, Any]],
        column_name: str,
    ) -> None:
        missing_mask = data_frame[column_name].isna()
        for index in data_frame.index[missing_mask]:
            issue_records.append(
                {
                    "linha_origem": int(data_frame.at[index, "linha_origem"]),
                    "severidade": "Erro",
                    "coluna": column_name,
                    "descricao": "Linha removida por ausencia de valor obrigatorio.",
                    "valor_original": data_frame.at[index, column_name],
                }
            )

    def _capture_invalid_date_issues(
        self,
        data_frame: pd.DataFrame,
        issue_records: list[dict[str, Any]],
    ) -> None:
        invalid_date_mask = data_frame["data_venda"].isna()
        for index in data_frame.index[invalid_date_mask]:
            issue_records.append(
                {
                    "linha_origem": int(data_frame.at[index, "linha_origem"]),
                    "severidade": "Erro",
                    "coluna": "data_venda",
                    "descricao": "Linha removida por data invalida ou ausente.",
                    "valor_original": data_frame.at[index, "data_venda_original"],
                }
            )

    def _capture_negative_value_issues(
        self,
        data_frame: pd.DataFrame,
        issue_records: list[dict[str, Any]],
        column_name: str,
    ) -> None:
        negative_mask = data_frame[column_name] < 0
        for index in data_frame.index[negative_mask]:
            issue_records.append(
                {
                    "linha_origem": int(data_frame.at[index, "linha_origem"]),
                    "severidade": "Erro",
                    "coluna": column_name,
                    "descricao": "Linha removida por conter valor negativo.",
                    "valor_original": data_frame.at[index, column_name],
                }
            )

    def _configure_logging(self, log_path: Path) -> None:
        formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
        file_handler = logging.FileHandler(log_path, encoding="utf-8")
        file_handler.setFormatter(formatter)
        stream_handler = logging.StreamHandler()
        stream_handler.setFormatter(formatter)
        self.logger.handlers.clear()
        self.logger.addHandler(file_handler)
        self.logger.addHandler(stream_handler)

    def _reset_logging(self) -> None:
        for handler in self.logger.handlers[:]:
            handler.close()
            self.logger.removeHandler(handler)

    @staticmethod
    def _normalize_column_name(column_name: Any) -> str:
        normalized = unicodedata.normalize("NFKD", str(column_name))
        normalized = normalized.encode("ascii", "ignore").decode("ascii")
        normalized = re.sub(r"[^0-9a-zA-Z]+", "_", normalized.strip())
        return normalized.strip("_").lower()

    def _resolve_column_name(self, column_name: Any) -> str:
        normalized_name = self._normalize_column_name(column_name)
        for canonical_name, aliases in COLUMN_ALIASES.items():
            if normalized_name == canonical_name or normalized_name in aliases:
                return canonical_name
        return normalized_name
