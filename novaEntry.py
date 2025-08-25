class NovaEntry:
    def __init__(self, id, name, firstname, lastname, regdate):
        self.id = id
        self.name = name
        if name == None:
            self.firstname = firstname
            self.lastname = lastname
            self.name = firstname + ' ' + lastname
        else:
            self.name = name
            names = name.split()
            self.firstname = names[0]
            self.lastname = names[1]
        self.regdate = regdate
    def getId(self):
        return self.id
    def getName(self):
        return self.name
    def getFirstName(self):
        return self.firstname
    def getLastName(self):
        return self.lastname
    def getRegDate(self):
        return self.regdate
    def printEntry(self):
        print("{}-{}-{}-{}-{}".format(self.id,self.name,self.firstname,self.lastname,self.regdate))