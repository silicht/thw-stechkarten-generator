import argparse
import importlib.metadata
import pathlib
import sys

from thw_stechkarten_generator.generator import Generator


def main():
    arguments = parse_arguments(sys.argv[1:])

    generator = Generator(arguments.input, arguments.diff, arguments.output, arguments.temp_path)
    generator.run()


def parse_arguments(args):
    version = importlib.metadata.version('thw-stechkarten-generator')
    parser = argparse.ArgumentParser(
        prog='thw-stechkarten-generator',
        description='Generiere Karten für die THW-Anwesenheitstafel'
    )

    parser.add_argument("-i", "--input",
                        required=True,
                        help='Path to xlsx file',
                        type=pathlib.Path)

    parser.add_argument("-d", "--diff",
                        help='Path to previous xlsx file',
                        type=pathlib.Path)

    parser.add_argument("-o", "--output",
                        help='Output directory (optional - directory of input file used if not set)',
                        type=pathlib.Path)

    parser.add_argument("-p", "--temp-path",
                        help='Path for temporary files',
                        type=pathlib.Path)

    parser.add_argument('--version',
                        action='version',
                        version=f'%(prog)s {version}')

    return parser.parse_args(args)


if __name__ == "__main__":
    main()
