'''Lesson 20 - [Jose Arturo Rojas Ramirez]'''
def main():
    import random
    my_list=[]
    for i in range(20):
        number=random.randint(1,100)
        my_list.append(number)

    print(my_list)
    print('Average: ',sum(my_list)/len(my_list))
    print('Max: ', max(my_list))
    print('Min: ', min(my_list))

if __name__ == '__main__':
    main()
