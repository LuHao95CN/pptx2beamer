# pptx2beamer: PowerPoint to LaTeX Beamer Converter

`pptx2beamer` is a Python-based tool designed to convert Microsoft PowerPoint (.pptx) presentations into LaTeX Beamer projects. The primary goal is to reproduce the original PowerPoint layout as faithfully as possible, including slide titles, body text, text boxes with relative positioning, and embedded images.

## Features

- Converts `.pptx` files to a LaTeX Beamer project.
- Extracts and converts slide titles and body text.
- Preserves relative positioning of text boxes and images.
- Exports and includes images and figures via `\\includegraphics`.
- Supports basic shapes (rendered as outlines).

## Requirements

- Python 3.8+
- `python-pptx` library
- `Jinja2` library
- A LaTeX distribution (e.g., TeX Live, MiKTeX) with `pdflatex`, `TikZ`, and `textpos` packages installed.

## Installation

1. **Clone the repository:**

   ```bash
   git clone https://github.com/your-username/pptx2beamer.git
   cd pptx2beamer
   ```

2. **Install Python dependencies:**

   ```bash
   pip install -r requirements.txt
   ```

3. **Ensure LaTeX packages are installed:**

   Make sure you have a working LaTeX distribution and the necessary packages (`tikz`, `textpos`) are available. If not, you might need to install them using your LaTeX package manager (e.g., `tlmgr install tikz textpos` for TeX Live).

## Usage

To convert a PowerPoint file, run the `converter.py` script with your input `.pptx` file:

```bash
python src/converter.py your_presentation.pptx --output output_directory --templates templates_directory
```

- `your_presentation.pptx`: Path to your input PowerPoint file.
- `--output` (optional): Directory where the generated LaTeX files and images will be saved. Defaults to `output`.
- `--templates` (optional): Directory containing the Jinja2 LaTeX templates. Defaults to `templates`.

**Example:**

```bash
python src/converter.py examples/input/sample.pptx --output examples/output
```

After conversion, navigate to the output directory and compile the `presentation.tex` file using `pdflatex`:

```bash
cd output_directory
pdflatex presentation.tex
```

This will generate a `presentation.pdf` file.

## Customization and Fine-tuning

The generated LaTeX output uses a Jinja2 template (`templates/beamer_template.tex.j2`). You can modify this template to:

- **Change Beamer theme:** Edit `\usetheme{metropolis}` to your preferred theme.
- **Adjust font sizes:** Modify the `\fontsize` commands within the template.
- **Refine positioning:** The current implementation uses `TikZ` and `textpos` for relative positioning. For more precise control, you can manually adjust the `x`, `y`, `w`, `h` values in the generated `.tex` file or modify the template to use different positioning strategies.
- **Add custom LaTeX commands:** Include any additional LaTeX packages or commands directly in `beamer_template.tex.j2`.

## Expected Limitations

While `pptx2beamer` aims for faithful reproduction, some aspects of complex PowerPoint presentations may not be perfectly translated:

- **Complex animations and transitions:** LaTeX Beamer does not directly support PowerPoint's animation and transition effects. These will be lost during conversion.
- **Embedded videos and audio:** These media types are not supported and will be ignored.
- **Advanced shapes and SmartArt:** While basic shapes are handled, complex shapes, SmartArt graphics, and intricate vector drawings might not be perfectly rendered or may appear as simple outlines.
- **Specific fonts:** If custom fonts are used in PowerPoint, they might not be available in LaTeX and will be replaced by default LaTeX fonts unless explicitly configured in the LaTeX template.
- **Exact pixel-perfect layout:** Due to differences in rendering engines and layout models between PowerPoint and LaTeX, achieving an *exact* pixel-perfect match can be challenging. The tool focuses on preserving relative spatial layout.
- **Charts and graphs:** Charts and graphs from PowerPoint are treated as images if embedded. If they are linked objects, they might not be converted.

## Contributing

Contributions are welcome! Please feel free to open issues or submit pull requests.

## License

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.
