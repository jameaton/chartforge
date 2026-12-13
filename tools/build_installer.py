"""Build a native installer from a PowerPoint-generated ChartForge.ppam."""

import argparse
from pathlib import Path
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import xml.etree.ElementTree as ET
from zipfile import BadZipFile, ZipFile

from build_addin import PPAM_MAIN


RIBBON = Path(__file__).resolve().parents[1] / "ribbon" / "customUI.xml"


def validate_addin(path):
    if path.suffix.lower() != ".ppam":
        raise ValueError("Expected a .ppam add-in. Run build_addin.py on the compiled .pptm first.")
    with ZipFile(path) as archive:
        if archive.testzip() is not None:
            raise ValueError("The add-in archive failed its integrity check.")
        types = ET.fromstring(archive.read("[Content_Types].xml"))
        if not any(part.get("ContentType") == PPAM_MAIN for part in types):
            raise ValueError("The input does not declare a PowerPoint add-in.")
        if archive.getinfo("ppt/vbaProject.bin").file_size == 0:
            raise ValueError("The add-in has an empty VBA project.")
        if archive.read("customUI/customUI.xml") != RIBBON.read_bytes():
            raise ValueError("The input ribbon differs from the current source. Rebuild the add-in first.")


def build_mac(addin, version, work, artifact):
    payload = work / "payload"
    image = work / "image"
    payload.mkdir()
    image.mkdir()
    payload.chmod(0o755)
    installed_addin = payload / "ChartForge.ppam"
    shutil.copyfile(addin, installed_addin)
    installed_addin.chmod(0o644)
    subprocess.run(
        [
            "pkgbuild", "--root", str(payload), "--identifier", "com.chartforge.powerpoint",
            "--version", version, "--install-location", "/Library/Application Support/ChartForge",
            str(image / "ChartForge.pkg"),
        ],
        check=True,
    )
    subprocess.run(
        ["hdiutil", "create", "-volname", "ChartForge", "-srcfolder", str(image),
         "-format", "UDZO", str(artifact)],
        check=True,
    )
    subprocess.run(["hdiutil", "verify", str(artifact)], check=True)


def build_windows(addin, version, work, artifact, compiler):
    shutil.copyfile(addin, work / "ChartForge.ppam")
    recipe = work / "chartforge.iss"
    shutil.copyfile(Path(__file__).with_name("chartforge.iss"), recipe)
    subprocess.run(
        [compiler, f"/DChartForgeVersion={version}", f"/O{work}",
         f"/F{artifact.stem}", str(recipe)],
        check=True,
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("addin", type=Path)
    parser.add_argument("version", help="Release version in major.minor.patch form")
    parser.add_argument("--output-dir", type=Path, default=Path("dist"))
    parser.add_argument("--iscc", default="ISCC.exe", help="Path to the Inno Setup 6 compiler")
    args = parser.parse_args()
    if not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", args.version):
        parser.error("version must be in major.minor.patch form")

    try:
        validate_addin(args.addin)
        if sys.platform == "darwin":
            filename = f"ChartForge-{args.version}.dmg"
        elif sys.platform == "win32":
            filename = f"ChartForge-{args.version}-Setup.exe"
        else:
            raise ValueError("Build the DMG on macOS and the setup EXE on Windows.")

        output = args.output_dir.resolve()
        output.mkdir(parents=True, exist_ok=True)
        destination = output / filename
        if destination.exists():
            raise FileExistsError(f"Output already exists: {destination}")
        with TemporaryDirectory(prefix="chartforge-", dir=output) as directory:
            work = Path(directory)
            artifact = work / filename
            if sys.platform == "darwin":
                build_mac(args.addin, args.version, work, artifact)
            else:
                build_windows(args.addin, args.version, work, artifact, args.iscc)
            artifact.rename(destination)
    except (OSError, ValueError, KeyError, BadZipFile, ET.ParseError, subprocess.CalledProcessError) as error:
        parser.exit(1, f"Installer build failed: {error}\n")
    print(f"Installer written to {destination}")


if __name__ == "__main__":
    main()
