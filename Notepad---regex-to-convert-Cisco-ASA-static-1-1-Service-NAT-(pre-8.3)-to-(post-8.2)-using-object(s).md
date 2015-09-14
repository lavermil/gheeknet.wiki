#### Option #1 - 1-1 Service NATs using only 1 Object for the REAL IP and provide CR/LF in the output.
##### Pre 8.3 Example:
```text
static (inside,outside) tcp 10.255.48.1 443 192.168.48.1 8443 netmask 255.255.255.255
```
#####Post 8.2 Example:
```text
object network OBJ-192.168.48.1-R8443-M443
  host 192.168.48.1
  static (inside,outside) 10.255.48.1 service tcp 8443 443
```

**Find what:** `(static \(.*,.*\)) (.*) (.*) (.*) (.*) (.*) netmask.*`

**Replace with:** `object network OBJ-\5-R\6-M\4\r\n host \5\r\n \1 \3 service \2 \6 \4`

#### Option #2 - 1-1 Service NATs using 2 Objects (REAL IP and MAPPED IP) and provide CR/LF in the output.
#####Pre 8.3 Example:
```text
static (inside,outside) tcp 10.255.48.1 443 192.168.48.1 8443 netmask 255.255.255.255
```
#####Post 8.2 Example:
```text
object network OBJ-10.255.48.1
  host 10.255.48.1
object network OBJ-192.168.48.1-R8443-M443
  host 192.168.48.1
  static (inside,outside) OBJ-10.255.48.1 service tcp 8443 443
```

**Find what:** `(static \(.*,.*\)) (.*) (.*) (.*) (.*) (.*) netmask.*`

**Replace with:** `object network OBJ-\3\r\n host \3\r\nobject network OBJ-\5-R\6-M\4\r\n host \5\r\n \1 \3 service \2 \6 \4`

#### Option #3 - Twice NAT doing 1-1 Service NATs using 2 Objects (REAL IP and MAPPED IP) and provide CR/LF in the output.
##### Pre 8.3 Example:
```text
static (inside,outside) tcp 10.255.48.1 443 192.168.48.1 8443 netmask 255.255.255.255
```
#####Post 8.2 Example:
```text
object network OBJ-10.255.48.1
  host 10.255.48.1
object network OBJ-192.168.48.1
  host 192.168.48.1
static (inside,outside) source static OBJ-10.255.48.1 OBJ-10.255.48.1 destination static OBJ-192.168.48.1 OBJ-192.168.48.1 service tcp 8443 443
```

**Find what:** `(static \(.*,.*\)) (.*) (.*) (.*) (.*) (.*) netmask.*`

**Replace with:** `object network OBJ-\3\r\n host \3\r\nobject network OBJ-\5\r\n host \5\r\n\1 source static OBJ-\3 OBJ-\3 destination static OBJ-\5 OBJ-\5 service \2 \6 \4`