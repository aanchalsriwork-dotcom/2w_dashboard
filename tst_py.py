ids = [1,2,3,5,6]
missing = []
for index, element in enumerate(ids):
    if index == 0:
        continue
    else:
        difference = ids[index]-ids[index-1]
        if difference > 1:
            missing.append(element-1)
        else:
            continue
print(missing)
    