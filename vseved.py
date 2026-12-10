import os

class Vseved():
    def provedi(self, dir):
        for root, dirs, files in os.walk(dir):
            for f in files:
                yield f"{root}/{f}"