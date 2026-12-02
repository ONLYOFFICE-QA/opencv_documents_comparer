# -*- coding: utf-8 -*-
from os.path import basename, splitext
from rich import print
import concurrent.futures

from host_tools import File
from s3wrapper import S3Wrapper


class S3Uploader:
    _exceptions: list = ['.DS_Store']

    def __init__(
            self,
            bucket_name: str = 'conversion-testing-files',
            region: str = 'us-east-1',
            check_duplicates: bool = True,
            cores: int = None
    ):
        """
        Initialize the S3Uploader instance.

        :param bucket_name: The name of the S3 bucket to upload files to.
        :param region: The AWS region where the S3 bucket is located.
        :param check_duplicates: A flag to determine whether to check for duplicate files.
        :param cores: The number of cores to use for concurrent uploads.
        """
        self.cores = int(cores) if cores else None
        self.check_duplicates = check_duplicates
        self.s3 = S3Wrapper(bucket_name=bucket_name, region=region)
        self.__all_s3_files = None
        self.__all_s3_files_lower = None
        self._checked_dirs = {}

    @property
    def all_s3_files(self) -> list:
        """
        Get the list of all files in the S3 bucket.
        """
        if self.__all_s3_files is None:
            self.update_all_s3_files()
        return self.__all_s3_files

    def update_all_s3_files(self) -> None:
        """
        Update the list of all files in the S3 bucket.
        """
        self.__all_s3_files = self._fetch_all_files()

    def update_all_s3_files_lower(self) -> None:
        """
        Update the list of all files in the S3 bucket in lowercase.
        """
        self.__all_s3_files_lower = [file_name.lower() for file_name in self.all_s3_files]

    def extend_all_s3_files(self, files: list) -> None:
        """
        Extend the list of all files in the S3 bucket.
        """
        if self.__all_s3_files is None:
            self.update_all_s3_files()
        else:
            self.__all_s3_files.extend(files)

    def extend_all_s3_files_lower(self, files: list) -> None:
        """
        Extend the list of all files in the S3 bucket in lowercase.
        """
        if self.__all_s3_files_lower is None:
            self.update_all_s3_files_lower()
        else:
            self.__all_s3_files_lower.extend([file_name.lower() for file_name in files])

    @property
    def all_s3_files_lower(self) -> list:
        """
        Get the list of all files in the S3 bucket in lowercase.
        """
        if self.__all_s3_files_lower is None:
            self.update_all_s3_files_lower()
        return self.__all_s3_files_lower

    def upload_file(self, file_path: str) -> bool:
        """
        Upload a single file to the S3 bucket.

        :param file_path: The local file path to upload.
        :return: True if the file was successfully uploaded, False otherwise.
        """
        # Extract file name and directory
        file_name = basename(file_path)
        s3_dir = splitext(file_name)[1][1:].lower()
        object_key = f"{s3_dir}/{file_name}"
        file_sha256 = File.get_sha256(file_path)

        # A file with the same name is already in S3: skip it if the content is the same
        file_in_s3 = self.get_s3_file_path(object_key) if object_key.lower() in self.all_s3_files_lower else None
        if file_in_s3:
            s3_object_sha256 = self.s3.get_sha256(file_in_s3)
            if s3_object_sha256 is None:
                print(f"[bold red]|ERROR| Can't get SHA256 of [magenta]{file_in_s3}[/], {file_name} skipped")
                return False

            if file_sha256 == s3_object_sha256:
                self._print_file_exists(file_name, file_in_s3)
                return False

        # The same content is already in S3 under another name
        if self.check_duplicates:
            s3_files = self._fetch_s3_files_sha256(s3_dir).get(file_sha256)
            if s3_files:
                self._print_duplicate_hash(file_name, s3_files)
                return False

        # Same name, different content: upload under a new name
        if file_in_s3:
            self._print_file_conflict(file_name, file_in_s3, file_sha256, s3_object_sha256)
            object_key = self._generate_unique_object_key(file_name, s3_dir)

        self.s3.upload(file_path, object_key)
        if file_in_s3:
            print(f'[yellow]File {file_name} uploaded as: [magenta]{object_key}[/]')

        self.extend_all_s3_files([object_key])
        self.extend_all_s3_files_lower([object_key])
        if s3_dir in self._checked_dirs:
            self._checked_dirs[s3_dir].setdefault(file_sha256, []).append(object_key)
        return True

    def _generate_unique_object_key(self, file_name: str, s3_dir: str) -> str:
        """
        Generate a unique object key for a file to be uploaded to S3.

        :param file_name: The name of the file.
        :param s3_dir: The S3 directory where the file will be uploaded.
        :return: A unique object key for the file.
        """
        base, ext = splitext(file_name)
        new_object_key = f"{s3_dir}/{base}{ext}"
        counter = 1
        while new_object_key.lower() in self.all_s3_files_lower:
            new_object_key = f"{s3_dir}/{base}_{counter}{ext}"
            counter += 1
        return new_object_key

    def _print_file_exists(self, file_name: str, file_in_s3: str) -> None:
        """
        Print a message indicating that the file already exists in S3.

        :param file_name: The name of the file.
        :param file_in_s3: The path of the file in S3.
        """
        print(f'[cyan]File [magenta]{file_name}[/] already exists in: [magenta]{self.s3.bucket}/{file_in_s3}[/]')

    def _print_file_conflict(self, file_name: str, file_in_s3: str, local_sha256: str, s3_sha256: str) -> None:
        """
        Print a message indicating a file conflict due to SHA256 mismatch.

        :param file_name: The name of the file.
        :param file_in_s3: The path of the file in S3.
        :param local_sha256: The SHA256 of the local file.
        :param s3_sha256: The SHA256 of the file in S3.
        """
        print(
            f'[bold red]File {file_name} conflict in [magenta]{self.s3.bucket}/{file_in_s3}[/]\n'
            f'SHA256 mismatch:\n{file_name} Local: [cyan]{local_sha256}[/]\n'
            f'{file_in_s3} S3: [magenta]{s3_sha256}[/]'
        )

    def _print_duplicate_hash(self, file_name: str, s3_file: str) -> None:
        """
        Print a message indicating a duplicate hash in S3.

        :param file_name: The name of the file.
        :param s3_file: The path of the file in S3 with the same hash.
        """
        print(
            f"[bold red] File [magenta]{file_name}[/] has the same hash as an existing file: "
            f"[magenta]{s3_file}[/] in S3."
        )

    def get_s3_file_path(self, object_key: str) -> str:
        """
        Get the path of a file in the S3 bucket with the same case as the local file.

        :param object_key: The object key of the file to get the path for.
        :return: The path of the file in the S3 bucket with the same case as the local file.
        """
        for s3_file in self.all_s3_files:
            if s3_file.lower() == object_key.lower():
                return s3_file
        return None

    def upload_from_dir(self, dir_path: str) -> None:
        """
        Upload all files from a given directory to the S3 bucket.

        :param dir_path: The directory path to upload files from.
        """
        for file_path in File.get_paths(dir_path, exceptions_files=self._exceptions):
            self.upload_file(file_path)

    def _fetch_all_files(self) -> list:
        """
        Fetch the list of all files currently stored in the S3 bucket.

        :return: A list of all files in the S3 bucket.
        """
        print(f"[green]|INFO| Fetching file list from S3 bucket: [magenta]{self.s3.bucket}[/]")
        return self.s3.get_files()

    def _fetch_s3_files_sha256(self, s3_dir: str) -> dict:
        """
        Fetch SHA256 hashes of the objects in an S3 directory or with its extension in other directories.

        :param s3_dir: The directory in the S3 bucket, named after the file extension.
        :return: A dictionary mapping SHA256 hashes to lists of object keys.
        """
        if s3_dir not in self._checked_dirs:
            print(f"[green]|INFO| Fetching SHA256 hashes from S3 directory: [magenta]{s3_dir}[/]")
            prefix = f"{s3_dir}/"
            object_keys = [
                key for key in self.all_s3_files
                if key.lower().startswith(prefix) or splitext(key)[1][1:].lower() == s3_dir
            ]
            self._checked_dirs[s3_dir] = self._get_objects_sha256(object_keys)
        return self._checked_dirs[s3_dir]

    def _get_objects_sha256(self, object_keys: list) -> dict:
        """
        Fetch SHA256 hashes for multiple S3 objects.

        :param object_keys: A list of object keys to fetch SHA256 hashes for.
        :return: A dictionary mapping SHA256 hashes to lists of object keys.
        """
        sha256_results, failed = {}, []

        def process_object(object_key: str) -> None:
            sha256 = self.s3.get_sha256(object_key)
            if sha256 is None:
                failed.append(object_key)
            else:
                sha256_results.setdefault(sha256, []).append(object_key)

        with concurrent.futures.ThreadPoolExecutor(max_workers=self.cores) as executor:
            futures = [executor.submit(process_object, object_key) for object_key in object_keys]
            self._handle_futures(futures)

        if failed:
            print(f"[bold red]|ERROR| Can't get SHA256, not checked for duplicates: [magenta]{failed}[/]")
        return sha256_results

    @staticmethod
    def _handle_futures(futures: list) -> None:
        """
        Handle the completion of all future tasks in the ThreadPoolExecutor.

        :param futures: A list of futures representing asynchronous tasks.
        """
        for future in concurrent.futures.as_completed(futures):
            try:
                future.result()
            except Exception as e:
                print(f"[bold red] Exception occurred: {e}")
