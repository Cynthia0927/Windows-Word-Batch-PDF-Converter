import os
import sys
import time
import argparse
import logging
from pathlib import Path

from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
import win32com.client

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')

SUPPORTED_EXT = ('.doc', '.docx')


def wait_for_ready(path: Path, timeout: float = 30.0) -> bool:
    start = time.time()
    last = -1
    while time.time() - start < timeout:
        try:
            size = path.stat().st_size
            if size == last:
                return True
            last = size
        except (OSError, FileNotFoundError):
            pass
        time.sleep(0.5)
    return False


class WordConverter:
    def __init__(self, visible: bool = False):
        self.word = win32com.client.Dispatch('Word.Application')
        self.word.Visible = visible

    def convert(self, src: Path, dst: Path) -> bool:
        try:
            doc = self.word.Documents.Open(str(src))
            doc.SaveAs(str(dst), FileFormat=17)
            doc.Close()
            logging.info(f'已转换: {src.name} -> {dst.name}')
            return True
        except Exception as e:
            logging.error(f'转换 {src} 时出错: {e}')
            return False

    def quit(self):
        try:
            self.word.Quit()
        except Exception:
            pass


class Handler(FileSystemEventHandler):
    def __init__(self, converter: WordConverter, folder: Path):
        super().__init__()
        self.converter = converter
        self.folder = folder

    def _try_convert(self, file_path: str):
        path = Path(file_path)
        if path.suffix.lower() not in SUPPORTED_EXT:
            return
        if not wait_for_ready(path):
            logging.warning(f'等待文件准备超时: {path.name}')
            return
        dst = path.with_suffix('.pdf')
        self.converter.convert(path, dst)

    def on_created(self, event):
        if event.is_directory:
            return
        logging.info(f'文件已创建: {event.src_path}')
        self._try_convert(event.src_path)

    def on_moved(self, event):
        if event.is_directory:
            return
        logging.info(f'文件已移动: {event.dest_path}')
        self._try_convert(event.dest_path)


def process_existing(folder: Path, converter: WordConverter):
    for entry in folder.iterdir():
        if entry.is_file() and entry.suffix.lower() in SUPPORTED_EXT:
            logging.info(f'发现已存在的文件: {entry.name}')
            if wait_for_ready(entry):
                dst = entry.with_suffix('.pdf')
                converter.convert(entry, dst)


def main():
    parser = argparse.ArgumentParser(description='监视文件夹并将 Word 文件转换为 PDF（需要 Windows 和 Office）。')
    parser.add_argument('folder', nargs='?', default='.', help='要监视的文件夹（默认：当前目录）')
    parser.add_argument('--visible', action='store_true', help='在转换过程中显示 Word')
    args = parser.parse_args()

    folder = Path(args.folder).resolve()
    if not folder.exists() or not folder.is_dir():
        logging.error(f'文件夹不存在: {folder}')
        sys.exit(1)

    logging.info(f'监视文件夹: {folder}')
    converter = WordConverter(visible=args.visible)

    try:
        process_existing(folder, converter)

        event_handler = Handler(converter, folder)
        observer = Observer()
        observer.schedule(event_handler, str(folder), recursive=False)
        observer.start()

        logging.info('已启动监视。按 Ctrl+C 停止。')
        try:
            while True:
                time.sleep(1)
        except KeyboardInterrupt:
            logging.info('正在停止...')
            observer.stop()
        observer.join()

    finally:
        converter.quit()


if __name__ == '__main__':
    main()
