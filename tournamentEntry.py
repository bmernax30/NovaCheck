class TournamentEntry:
    def __init__(self, name, firstname, lastname, division, nova):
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
        self.division = division
        self.nova = nova
    
    def getName(self):
        return self.name
    def getFirstName(self):
        return self.firstname
    def getLastName(self):
        return self.lastname
    def getDivision(self):
        return self.division
    def getNova(self):
        return self.nova
    def printEntry(self):
        print("{}-{}-{}-{}-{}".format(self.name,self.firstname,self.lastname,self.division,self.nova))