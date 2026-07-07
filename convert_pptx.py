import os
import sys
import time
from pathlib import Path
from colorama import init, Fore, Style

init(autoreset=True)


def print_ok(msg):
    print(f"{Fore.GREEN}{msg}{Style.RESET_ALL}")


def print_error(msg):
    print(f"{Fore.RED}{msg}{Style.RESET_ALL}")


def print_warn(msg):
    print(f"{Fore.YELLOW}{msg}{Style.RESET_ALL}")


def print_info(msg):
    print(f"{Fore.CYAN}{msg}{Style.RESET_ALL}")


def print_header(msg):
    print(f"\n{Fore.MAGENTA}{Style.BRIGHT}{'='*50}{Style.RESET_ALL}")
    print(f"{Fore.MAGENTA}{Style.BRIGHT}{msg}{Style.RESET_ALL}")
    print(f"{Fore.MAGENTA}{Style.BRIGHT}{'='*50}{Style.RESET_ALL}")


def print_step(msg):
    print(f"  {Fore.BLUE}->{Style.RESET_ALL} {msg}")


def convert_pptx_to_png(source_dir: Path) -> int:
    try:
        import win32com.client
    except ImportError:
        print_error("Error: pywin32 not installed. Run: pip install pywin32")
        return 0

    pptx_files = list(source_dir.glob("*.pptx"))
    if not pptx_files:
        print_warn(f"No .pptx files found in {source_dir}")
        return 0

    print_header("PPTX TO PNG CONVERTER")
    print_info(f"Found {len(pptx_files)} PPTX file(s) to convert")

    powerpoint = win32com.client.Dispatch("PowerPoint.Application")
    powerpoint.Visible = True

    converted = 0
    for pptx_path in pptx_files:
        folder_name = pptx_path.stem
        output_dir = source_dir / folder_name
        output_dir.mkdir(exist_ok=True)

        print(f"\n{Style.BRIGHT}Converting: {pptx_path.name}{Style.RESET_ALL}")
        try:
            presentation = powerpoint.Presentations.Open(os.path.abspath(pptx_path))
            slide_count = presentation.Slides.Count
            print_step(f"{Fore.CYAN}{slide_count} slide(s) found{Style.RESET_ALL}")

            for i in range(1, slide_count + 1):
                slide = presentation.Slides(i)
                slide_path = output_dir / f"Slide{i}.png"
                slide.Export(str(slide_path), "PNG", 13333, 7500)
                print_step(f"{Fore.GREEN}Exported:{Style.RESET_ALL} Slide{i}.png")

            presentation.Close()
            converted += 1
            print_ok(f"  Done: {folder_name}/")
        except Exception as e:
            print_error(f"  ERROR converting {pptx_path.name}: {e}")

    try:
        powerpoint.Quit()
    except Exception:
        pass

    print(f"\n{Style.BRIGHT}Converted {Fore.GREEN}{converted}{Style.RESET_ALL}{Style.BRIGHT}/{Style.RESET_ALL}{Style.BRIGHT}{len(pptx_files)}{Style.RESET_ALL} PPTX file(s)")
    return converted


if __name__ == "__main__":
    script_dir = Path(__file__).parent
    source = Path(sys.argv[1]) if len(sys.argv) > 1 else script_dir / "Dash_images"
    convert_pptx_to_png(source)
