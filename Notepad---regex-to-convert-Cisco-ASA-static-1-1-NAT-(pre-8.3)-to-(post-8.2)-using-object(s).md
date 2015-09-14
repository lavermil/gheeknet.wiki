#### Option #1 - 1-1 NATs using only 1 Object for the REAL IP and provide CR/LF in the output.
#####Pre 8.3 Example:
```cisco
static (inside,outside) 10.255.48.1 192.168.48.1 netmask 255.255.255.255
```
#####Post 8.2 Example:  
```cisco
object network OBJ-192.168.48.1
  host 192.168.48.1
  static (inside,outside) 10.255.48.1
``` 

**Find what:** `(static \(.*,.*\)) (.*) (.*) netmask.*`  
**Replace with:** `object network OBJ-\3\r\n host \3\r\n \1 \2`  
 
#### Option #2 - 1-1 NATs using only 1 Object for the (REAL IP and MAPPED IP) and provide CR/LF in the output.  
#####Pre 8.3 Example:  
```cisco
static (inside,outside) 10.255.48.1 192.168.48.1 netmask 255.255.255.255
```  
#####Post 8.2 Example:  
```cisco
object network OBJ-10.255.48.1
  host 10.255.48.1
object network OBJ-192.168.48.1
  host 192.168.48.1
  static (inside,outside) OBJ-10.255.48.1
```  
 **Find what:** `(static \(.*,.*\)) (.*) (.*) netmask.*`  
**Replace with:** `object network OBJ-\2\r\n host \2\r\nobject network OBJ-\3\r\n host \3\r\n \1 OBJ-\2`