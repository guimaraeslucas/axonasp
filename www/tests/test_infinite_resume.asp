<%
'This script WILL trigger an AxonASP runtime error '00000000'
'AxonASP Error [4010] Response buffer limit exceeded | Response buffering exceeded the configured limit of 4194304 bytes 
'Because AxonASP has a fixed limit on the response buffer size and uses goroutines to handle requests, 
'this kind of issue will not be able to bring the whole server down.
On Error GoTo HandleError
HandleError:
Response.Write "1"
Resume
%>
