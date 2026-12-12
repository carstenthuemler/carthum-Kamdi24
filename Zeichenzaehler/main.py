def count_characters(text: str) -> int:
    return len(text)


def ask_continue() -> bool:
    while True:
        answer = input("Möchtest du noch eine Eingabe machen? (j/n): ").strip().lower()
        if answer in ("j", "ja", "y", "yes"):
            return True
        if answer in ("n", "nein", "no"):
            return False
        print("Bitte gib 'j' (ja) oder 'n' (nein) ein.")


def main() -> None:
    try:
        while True:
            text = input("Bitte gib einen Text ein: ")
            count = count_characters(text)
            print(f"Anzahl der Zeichen: {count}")

            if not ask_continue():
                print("Programm wird beendet.")
                break
    except (KeyboardInterrupt, EOFError):
        print("\nProgramm wird beendet.")


if __name__ == "__main__":
    main()
