# Bingexcel User Guide

1. [Overview](#TOC-Overview)
2. [Goals for BingExcel](#TOC-Goals-for-BingExcel)
3. [Using BingExcel](#TOC-Using-BingExcel)
  * [Using BingExcel with Maven](#TOC-BingExcel-With-Maven)
  * [Primitives Examples](#TOC-Primitives-Examples)
  * [converter Examples](#TOC-Object-Examples)
  * [converter Examples2 Global-converter](#TOC-Object-Examples2)

4. [Using Event model](#TOC-Using-Event)
  * [BingExcelEvent provided]()
  * [The underlying method For read excel]()

## <a name="TOC-Overview"></a>Overview

BingExcel is a Java library that can be used to convert  Excel(MS) into their Java Objects representation. It can also be used to convert Java Object-list  to an Excel( which not done).


## <a name="TOC-Goals-for-BingExcel"></a>Goals for BingExcel

* Provide easy to use mechanisms  to convert Excel to Java Objects and vice-versa
* Allow pre-existing `List objects` to be converted to and from Excel file
* Allow custom read  big data




## <a name="TOC-Using-BingExcel"></a>Using BingExcel

The primary class to use is [`BingExcel`](https://github.com/bingyulei007/bingExcel/blob/master/excel/src/main/java/com/bing/excel/core/BingExcel.java) which you can just create by calling `BingExcelBuilder.builder()`. It is also a class  that can be used to registe a `FieldConverter` which can be used in field-conversion.

## <a name="TOC-BingExcel-With-Maven"></a>Using BingExcel with Maven
To use BingExcel with Maven, you should to add  the following dependency in your pom.xml:

```xml
<dependencies>
    <dependency>
			<groupId>org.apache.commons</groupId>
			<artifactId>commons-lang3</artifactId>
			<version>3.3.2</version>
		</dependency> 
		
		<dependency>
			<groupId>org.apache.poi</groupId>
			<artifactId>poi</artifactId>
			<version>3.13</version>
		</dependency>

		
		<dependency>
			<groupId>xerces</groupId>
			<artifactId>xercesImpl</artifactId>
			<version>2.11.0</version>
		</dependency>

		<dependency>
			<groupId>org.apache.poi</groupId>
			<artifactId>poi-ooxml</artifactId>
			<version>3.13</version>
		</dependency>
		
		<dependency>
			<groupId>com.google.guava</groupId>
			<artifactId>guava</artifactId>
			<version>18.0</version>
		</dependency>
</dependencies>
```

Unfortunately ,You must to import manually  bingexcel.jar ,U can load the jar form [百度云-BingExcel](http://pan.baidu.com/s/1sjUXqJb) or [CSDN-BingExcel](http://download.csdn.net/detail/bingyulei007/9469183).

### <a name="TOC-Primitives-Examples"></a>Primitives Examples

```java
    @Test
	public void readExcelTest() throws URISyntaxException {
		// InputStream in = Person.class.getResourceAsStream("/person.xlsx");
		URL url = Person.class.getResource("/person.xlsx");
		File f = new File(url.toURI());
        //构造实例
		BingExcel bing = BingExcelBuilder.toBuilder().builder();
		try {
			SheetVo<Person> vo = bing.readFile(f, Person.class, 1);
			System.out.println(vo.getSheetIndex());
			System.out.println(vo.getSheetName());
			System.out.println(vo.getObjectList());
		} catch (Exception e) {
			e.printStackTrace();
		}

	}

// model entity
	public class Person {
		@CellConfig(index = 1)//对应excel中的列，从0开始
		private int age;
		@CellConfig(index = 0)
		private String name;
		@CellConfig(index = 3)
		private Double salary;

		public String getName() {
			return name;
		}

		public void setName(String name) {
			this.name = name;
		}

		public int getAge() {
			return age;
		}

		public Double getSalary() {
			return salary;
		}

		public String toString() {
			return MoreObjects.toStringHelper(this.getClass()).omitNullValues()
					.add("name", name).add("age", age).add("salary", salary)
					.toString();
		}
	}
```
`@CellConfig` the value `index` relation the excel colume num,started 0.

### <a name="TOC-Object-Examples"></a>Converter Examples

```java
    @Test
	public void readExcelTest() throws URISyntaxException {
		// InputStream in = Person.class.getResourceAsStream("/person.xlsx");
		URL url = Salary.class.getResource("/salary.xlsx");
		File f = new File(url.toURI());

		BingExcel bing = BingExcelBuilder.toBuilder().builder();
		try {
			SheetVo<Salary> vo = bing.readFile(f, Salary.class, 1);
			System.out.println(vo.getSheetIndex());
			System.out.println(vo.getSheetName());
			List<Salary> objectList = vo.getObjectList();
			for (Salary salary : objectList) {
				System.out.println(salary);
			}
		} catch (Exception e) {
			e.printStackTrace();
		}

	}

// model entity
public  class Salary {
		
		@CellConfig(index = 1)
		private String employNum;
		
		
		@CellConfig(index = 12)
		private Double salary;
		
		@CellConfig(index = 14)//使用默认转换器
		private Date trueDate;
		
		@CellConfig(index = 13)
		@BingConvertor(DateTestConverter.class)//自定义转换器
		private Date atypiaDate;
		
		
		
		
		// 其他变量可以这样定义。
		private transient String test;

		public String toString() {
			return MoreObjects.toStringHelper(this.getClass()).omitNullValues()
					.add("employNum", employNum)
					.add("salary", salary)
					.add("trueDate", trueDate)
					 .add("atypiaDate", atypiaDate)
					 
					.toString();
		}
	}

// user converter
public  class DateTestConverter implements FieldValueConverter {


		@Override
		public void toObject(Object source) {
			// TODO Auto-generated method stub

		}

		@Override
		public boolean canConvert(Class<?> clz) {
			return clz.equals(Date.class);
		}

		@Override
		public Object fromString(String cell) {

			if (StringUtils.isBlank(cell)) {
				return null;
			}
			try {
				return StringParseUtil.convertYMDT2Date(cell);
			} catch (ParseException e) {
				
				throw new RuntimeException(e);
			}
		}

	}
```

Note that the converter should implements FieldValueConverter.
## <a name="TOC-Object-Examples2"></a>converter Examples2 Global-converter
U also can register a global converter for [`BingExcel`](https://github.com/bingyulei007/bingExcel/blob/master/excel/src/main/java/com/bing/excel/core/BingExcel.java) .if you do, you might want to follow this advice.

```java
 BingExcelBuilder.toBuilder().registerFieldConverter(Date.class, new MyDateConverter()).builder();

//define MyDateConverter
public class MyDateConverter extends AbstractFieldConvertor{

		@Override
		public boolean canConvert(Class<?> clz) {
			
			return Date.class.isAssignableFrom(clz);
		}

		@Override
		public Object fromString(String cell, ConverterHandler converterHandler,Class type) {
			if (StringUtils.isBlank(cell)) {
				return null;
			}
			try {
                                //parse str to Date
				return StringParseUtil.convertYMDT2Date(cell);
			} catch (ParseException e) {

				throw new RuntimeException(e);
			}
		}
		
	}
```
待续