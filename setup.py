from pathlib import Path
from setuptools import find_packages, setup

setup(
    name="cutcli",
    version="0.1.0",
    description="CLI for converting PPT to narrated teaching videos with basic clip editing",
    package_dir={"": "src"},
    packages=find_packages("src"),
    python_requires=">=3.9",
    include_package_data=True,
    install_requires=[
        "imageio-ffmpeg>=0.4.9",
        "pypdfium2>=4.30.0",
        "pyttsx3>=2.90",
    ],
    entry_points={
        "console_scripts": [
            "cutcli=cutcli.cli:main",
            "cutcli-agent=cutcli.cli:main",
        ]
    },
)
