import pandas as pd
from rich import print

from frameworks.report import Report
from .x2ttester_conversion import X2tTesterConversion


class ErrorHandler:
    check_exit_codes = ['88', '88.0']
    result_columns = ['Output size', 'Exit code', 'Log']
    max_rechecks = 6

    def __init__(self, conversion: X2tTesterConversion, report: str):
        self.conversion = conversion
        self.report = report

    def handle_errors(self) -> None:
        """
        Rechecks conversions with exit code 88 and replaces only their rows in the report with the new results.
        """
        if self.conversion.config.trough_conversion:
            # The report has names of intermediate files (a.doct), x2ttester does not find them in the input folder.
            print("[magenta]|INFO| Exit_code 88 is not rechecked in t-format mode")
            return

        df = Report.read(self.report, dtype=str)
        for _ in range(self.max_rechecks):
            files = self._files_with_error88(df)
            print(f"[magenta]|INFO| Files with Exit_code 88 to check: {files}")
            if not files:
                return
            recheck = self._read_recheck(self.conversion.from_files_list(files))
            if recheck is not None:
                df = self._apply_recheck(df, recheck)
                df.to_csv(self.report, sep='\t', index=False)

        print(f"[red]|WARNING| Files with Exit_code 88 after all rechecks: {self._files_with_error88(df)}")

    @staticmethod
    def _read_recheck(report: str) -> pd.DataFrame | None:
        """
        Reads the report of a recheck.

        :param report: Path to the x2ttester report.
        :return: DataFrame with the report, None if x2ttester was interrupted.
        """
        try:
            df = Report.read(report, dtype=str)
            if df['Input file'].str.startswith('Time: ').any():  # x2ttester writes this row at the very end
                return df
        except ValueError:  # an empty or cut file
            pass
        print(f"[red]|WARNING| The recheck was interrupted, its report is ignored: {report}")
        return None

    def _apply_recheck(self, df: pd.DataFrame, recheck: pd.DataFrame) -> pd.DataFrame:
        """
        Puts the results of the recheck into the rows with exit code 88. The order of the rows and their Time stay:
        Time is counted from the start of the file, durations are computed from the previous row.

        :param df: Main x2ttester report.
        :param recheck: Finished x2ttester report of the recheck.
        :return: Main report with the new results.
        """
        results = recheck.set_index(self._conversions(recheck))[self.result_columns]
        results = results[~results.index.duplicated()]
        conversions = self._conversions(df)
        error88 = self._is_error88(df)
        rechecked = error88 & conversions.isin(results.index)
        df.loc[rechecked, self.result_columns] = results.loc[conversions[rechecked]].to_numpy()

        # An errorsOnly report omits a conversion because it passed.
        return df[~error88 | rechecked] if self.conversion.config.errors_only else df

    def _is_error88(self, df: pd.DataFrame) -> pd.Series:
        return df['Exit code'].isin(self.check_exit_codes)

    def _files_with_error88(self, df: pd.DataFrame) -> list:
        return df[self._is_error88(df)]['Input file'].unique().tolist()

    @staticmethod
    def _conversions(df: pd.DataFrame) -> pd.Series:
        return df['Input file'] + '\t' + df['Direction']
