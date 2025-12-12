class PipelineLogger:
    def __init__(self):
        self._messages = []

    def log(self, msg: str) -> None:
        self._messages.append(msg)

    def get_messages(self):
        return list(self._messages)