from setuptools import setup, find_packages

setup(
    name="imap-sender-report",
    version="1.0.0",
    description="IMAP Sender Report: audit senders and recipients with CSV, TAB, XLSX, and JSON export",
    author="Michel Sijmons",
    author_email="imap-sender-report@sijmons.net",
    url="https://github.com/mickert/imap-sender-report",
    license="MIT",
    packages=find_packages(exclude=("tests",)),
    python_requires=">=3.8",
    install_requires=[
        "openpyxl>=3.1.0",
    ],
    classifiers=[
        "Programming Language :: Python :: 3",
        "License :: OSI Approved :: MIT License",
        "Operating System :: OS Independent",
    ],
    entry_points={
        "console_scripts": [
            "imap-sender-report=imap_sender_report:main",
        ],
    },
)
