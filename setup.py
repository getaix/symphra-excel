from setuptools import setup, find_packages

with open("README.md", "r", encoding="utf-8") as fh:
    long_description = fh.read()

setup(
    name="symphra-excel",
    version="0.1.0",
    author="getaix",
    author_email="develop@getaix.tech",
    description="一个功能强大的Python Excel处理库，提供现代化的API接口和高性能的数据处理能力",
    long_description=long_description,
    long_description_content_type="text/markdown",
    url="https://github.com/getaix/symphra-excel",
    packages=find_packages(),
    classifiers=[
        "Development Status :: 4 - Beta",
        "Intended Audience :: Developers",
        "License :: OSI Approved :: MIT License",
        "Operating System :: OS Independent",
        "Programming Language :: Python :: 3",
        "Programming Language :: Python :: 3.11",
        "Programming Language :: Python :: 3.12",
        "Programming Language :: Python :: 3.13",
        "Topic :: Office/Business :: Financial :: Spreadsheet",
        "Topic :: Software Development :: Libraries :: Python Modules",
        "Topic :: Text Processing :: Markup",
    ],
    python_requires=">=3.11",
    install_requires=[
        "openpyxl>=3.1.0",
        "jinja2>=3.1.0",
        "pandas>=2.0.0",
        "pillow>=10.0.0",
        "python-dateutil>=2.8.0",
        "aiofiles>=23.0.0",
        "asyncio>=3.4.3",
    ],
    extras_require={
        "dev": [
            "pytest>=7.0.0",
            "pytest-asyncio>=0.21.0",
            "pytest-cov>=4.0.0",
            "black>=23.0.0",
            "flake8>=6.0.0",
            "mypy>=1.0.0",
            "pre-commit>=3.0.0",
        ],
        "docs": [
            "sphinx>=6.0.0",
            "sphinx-rtd-theme>=1.2.0",
            "sphinx-autodoc-typehints>=1.20.0",
        ],
    },
    entry_points={
        "console_scripts": [
            "symphra-excel=symphra_excel.cli:main",
        ],
    },
    include_package_data=True,
    zip_safe=False,
)
