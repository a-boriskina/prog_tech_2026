from time import time
from tqdm import tqdm
import settings
from intro import intro
from letopisec import Letopisec
from vseved import Vseved

def main():
    start = time()
    intro()
    v = Vseved()
    letopisec = Letopisec('screpysh.sqlite3')
    count = letopisec.rebuild(tqdm(v.provedi(settings.DATADIR), unit=' файл(а/ов)'))
    print(letopisec.preview())
    print(f'Итого обработано: {count} файл(а/ов).')
    print(f'Время работы: {time()-start} секунд(а/ы).')

# функция main запустится, если файл вызван напрямую
if __name__ == '__main__':
    main()