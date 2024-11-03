import argparse
import sys

from magnet_generator.generator import Generator


def main():
    arguments = parse_arguments(sys.argv[1:])

    generator = Generator(arguments.input, arguments.output)
    generator.run()


def parse_arguments(args):
    parser = argparse.ArgumentParser(
        prog='MagnetGenerator',
        description='Generiere Karten für die THW-Anwesenheitstafel'
    )

    parser.add_argument("-i", "--input",
                        required=True,
                        help='Path to xlsx file',
                        type=str)

    parser.add_argument("-o", "--output",
                        required=True,
                        help='Output file',
                        type=str)

    return parser.parse_args(args)


if __name__ == "__main__":
    main()
