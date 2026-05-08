import os

base_path = r'D:\panze（用户分身）\user\raptor作业'

# 修复Sum.rap
sum_content = '''<?xml version="1.0"?>
<flowchart>
<start>
<name>Start</name>
<next>Input</next>
</start>
<input>
<name>Input</name>
<variable>N</variable>
<next>Assign1</next>
</input>
<assign>
<name>Assign1</name>
<variable>sum</variable>
<expression>0</expression>
<next>Assign2</next>
</assign>
<assign>
<name>Assign2</name>
<variable>i</variable>
<expression>1</expression>
<next>Loop</next>
</assign>
<loop>
<name>Loop</name>
<condition>i &lt;= N</condition>
<yes>Assign3</yes>
<no>Output</no>
</loop>
<assign>
<name>Assign3</name>
<variable>sum</variable>
<expression>sum + i</expression>
<next>Assign4</next>
</assign>
<assign>
<name>Assign4</name>
<variable>i</variable>
<expression>i + 1</expression>
<next>Loop</next>
</assign>
<output>
<name>Output</name>
<text>"1到" + N + "的和为：" + sum</text>
<next>End</next>
</output>
<end>
<name>End</name>
</end>
</flowchart>'''

with open(os.path.join(base_path, 'Sum.rap'), 'w', encoding='utf-8') as f:
    f.write(sum_content)
print('Sum.rap修复完成')

# 修复PrimeNumber.rap
prime_content = '''<?xml version="1.0"?>
<flowchart>
<start>
<name>Start</name>
<next>Input</next>
</start>
<input>
<name>Input</name>
<variable>N</variable>
<next>Selection1</next>
</input>
<selection>
<name>Selection1</name>
<condition>N &lt;= 1</condition>
<yes>Output1</yes>
<no>Assign1</no>
</selection>
<assign>
<name>Assign1</name>
<variable>isPrime</variable>
<expression>true</expression>
<next>Assign2</next>
</assign>
<assign>
<name>Assign2</name>
<variable>i</variable>
<expression>2</expression>
<next>Loop</next>
</assign>
<loop>
<name>Loop</name>
<condition>i &lt; N</condition>
<yes>Selection2</yes>
<no>Output2</no>
</loop>
<selection>
<name>Selection2</name>
<condition>N mod i = 0</condition>
<yes>Assign3</yes>
<no>Assign4</no>
</selection>
<assign>
<name>Assign3</name>
<variable>isPrime</variable>
<expression>false</expression>
<next>Output2</next>
</assign>
<assign>
<name>Assign4</name>
<variable>i</variable>
<expression>i + 1</expression>
<next>Loop</next>
</assign>
<output>
<name>Output1</name>
<text>N + "不是素数"</text>
<next>End</next>
</output>
<output>
<name>Output2</name>
<text>N + "是素数"</text>
<next>End</next>
</output>
<end>
<name>End</name>
</end>
</flowchart>'''

with open(os.path.join(base_path, 'PrimeNumber.rap'), 'w', encoding='utf-8') as f:
    f.write(prime_content)
print('PrimeNumber.rap修复完成')

# 修复Search.rap
search_content = '''<?xml version="1.0"?>
<flowchart>
<start>
<name>Start</name>
<next>Assign1</next>
</start>
<assign>
<name>Assign1</name>
<variable>array</variable>
<expression>[10, 25, 30, 45, 50, 65, 70]</expression>
<next>Input</next>
</assign>
<input>
<name>Input</name>
<variable>target</variable>
<next>Assign2</next>
</input>
<assign>
<name>Assign2</name>
<variable>found</variable>
<expression>false</expression>
<next>Assign3</next>
</assign>
<assign>
<name>Assign3</name>
<variable>position</variable>
<expression>-1</expression>
<next>Assign4</next>
</assign>
<assign>
<name>Assign4</name>
<variable>i</variable>
<expression>0</expression>
<next>Loop</next>
</assign>
<loop>
<name>Loop</name>
<condition>i &lt; length(array) AND found = false</condition>
<yes>Selection</yes>
<no>Selection2</no>
</loop>
<selection>
<name>Selection</name>
<condition>array[i] = target</condition>
<yes>Assign5</yes>
<no>Assign6</no>
</selection>
<assign>
<name>Assign5</name>
<variable>found</variable>
<expression>true</expression>
<next>Assign7</next>
</assign>
<assign>
<name>Assign7</name>
<variable>position</variable>
<expression>i</expression>
<next>Assign6</next>
</assign>
<assign>
<name>Assign6</name>
<variable>i</variable>
<expression>i + 1</expression>
<next>Loop</next>
</assign>
<selection>
<name>Selection2</name>
<condition>found = true</condition>
<yes>Output1</yes>
<no>Output2</no>
</selection>
<output>
<name>Output1</name>
<text>"找到目标，位置为：" + position</text>
<next>End</next>
</output>
<output>
<name>Output2</name>
<text>"未找到目标"</text>
<next>End</next>
</output>
<end>
<name>End</name>
</end>
</flowchart>'''

with open(os.path.join(base_path, 'Search.rap'), 'w', encoding='utf-8') as f:
    f.write(search_content)
print('Search.rap修复完成')

print('所有文件修复完成！')
