#列表（可放数字、字母，从左到右索引为0-3，从右到左索引为-1到-4）
print("\n==============")
list=[[1,2,3],123,'123',123.0]
print(list)
print(list[0])#输出列表第1个元素
print(list[1:3])#输出列表从1-3的元素，从索引为1的元素，不包括第3个元素
print(list[2:])#输出列表从第2个开始到末尾的元素
print(list[:2])#输出列表前2个元素
print(list[-3:-1])#输出时，只能从左到右

#列表，（start:end:step)
numbers=[0,1,2,3,4,5,6,7,8,9,10]
print(numbers[::1])
print(numbers[::-1])
print(numbers[1:5:2])

#遍历列表
for i,num in enumerate(numbers):
 print(f"{i}:{num}")


#数据类型转换
age="23"
print(age)
print(type(age))
age=int(age)
print(type(age))

#条件语句
print("\n==================")
TOP_K="5"
dict={}#空字典

if isinstance(TOP_K,int):
 dict["TOP_K"]=TOP_K
else:
 dict["TOP_K"]=int(TOP_K)
print(type(dict["TOP_K"]))

#函数,如果是其他文件的函数，想引用就使用import
print("\n==================")
def sum(a,b):
 sum=a+b
 return sum

from my_math import mu

num1=20
num2=45
num3=sum(num1,num2)
print(num3)

num4=mu(num2)
print(num4)

#"while循环语句"
a=1
while a<20:
  a+=2
  print(a)

#循环常用的两个要点
ran=range(10,20)
print(ran)

#把偶数、奇数分开
numbers=[10,11,22,43,14,25]
even,odd=[],[]
while len(numbers)>0:
 num=numbers.pop()
 if(num%2==0):
  even.append(num)
 else:
  odd.append(num)

print(even)
print(odd)

#循环常用要点
print("\n=======range遍历列表=======")
numbers=[10,11,22,43,14,25]
for index in range(len(numbers)):
 print(numbers[index])

print("\n=====获取索引为0-3的元素=======")
for index in range(0,3):
 print(numbers[index])

#类与对象
print("\n=======创造一个类=======")
class Person:
  #类属性
  place="学校"

  #实列属性
  #init函数一共是4个下划线
  def __init__(self,name,age,xingbie,work="学生"):
    self.name=name
    self.age=age
    self.xingbie=xingbie
    self.work=work
    
  def get_xingbie(self) ->str:
   if self.xingbie =="男":
    return print("男生宿舍")
  
   if self.xingbie =="女":
    return print("女生宿舍")
   
  def get_chengnian(self) ->str:
   if self.age >=18:
    print("该学生已成年")

   else:
    print("该学生未成年")
        
person1=Person("张三",25,"男")  
person2=Person("罗楠",22,"女")      
print(f"{person1.name}") 
print(f"{person1.age}") 
print(f"{person1.work}")
person1.get_xingbie()
person1.get_chengnian()

print(f"{person2.name}") 
print(f"{person2.place}") 
