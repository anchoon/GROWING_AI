
class AIBrain:

    def __init__(self, name):
        self.name = name
        self.version = "0.1"

    def introduce(self):
        return f"""
안녕하세요.
저는 {self.name}입니다.

현재 버전: {self.version}
목표: 앱과 웹서비스를 개발하고 배포하는 AI
"""

    def think(self, question):
        return f"질문을 받았습니다: {question}"
