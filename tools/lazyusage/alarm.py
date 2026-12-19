class Alarm:
    def __init__(self):
        self.busy = 0
        self.reason = ''

    def sample(self, children, minute, threshold):
        self.busy = self.busy + 1 if minute >= 20 else 0
        before = self.reason
        reasons = []
        if children >= threshold:
            reasons.append('活跃子代理')
        if self.busy >= 2:
            reasons.append('消息密集')
        self.reason = ' + '.join(reasons)
        if bool(before) == bool(self.reason):
            return ''
        return self.reason or '已恢复'

