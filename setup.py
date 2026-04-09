from setuptools import setup, find_packages

setup(
    name="md2pptx",
    version="1.0.0",
    description="AI-powered Markdown to PowerPoint converter",
    packages=find_packages(),
    python_requires=">=3.10",
    install_requires=[
        "python-pptx>=1.0.0",
        "anthropic>=0.70.0",
        "pydantic>=2.0.0",
        "Pillow>=10.0.0",
    ],
    entry_points={
        "console_scripts": [
            "md2pptx=md2pptx.cli:main",
        ],
    },
)
