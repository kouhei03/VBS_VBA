>>SOURCE FORMAT FREE
       IDENTIFICATION DIVISION.
       PROGRAM-ID. ACCOUNT-OPEN-CLOSE.

       ENVIRONMENT DIVISION.
       INPUT-OUTPUT SECTION.
       FILE-CONTROL.
           SELECT MASTER-FILE ASSIGN TO "account_master.dat"
               ORGANIZATION IS LINE SEQUENTIAL.
           SELECT TRANSACTION-FILE ASSIGN TO "account_transactions.dat"
               ORGANIZATION IS LINE SEQUENTIAL.
           SELECT MASTER-OUTPUT ASSIGN TO "account_master_output.dat"
               ORGANIZATION IS LINE SEQUENTIAL.
           SELECT REPORT-FILE ASSIGN TO "account_process_report.dat"
               ORGANIZATION IS LINE SEQUENTIAL.

       DATA DIVISION.
       FILE SECTION.
       FD  MASTER-FILE.
       01  MASTER-RECORD PIC X(90).

       FD  TRANSACTION-FILE.
       01  TRANSACTION-RECORD PIC X(100).

       FD  MASTER-OUTPUT.
       01  MASTER-OUTPUT-RECORD PIC X(90).

       FD  REPORT-FILE.
       01  REPORT-RECORD PIC X(120).

       WORKING-STORAGE SECTION.
       01  ACCOUNT-TABLE.
           05  ACCOUNT-ENTRY OCCURS 1000 TIMES.
               10  ACCOUNT-NUMBER PIC X(10).
               10  ACCOUNT-BRANCH PIC X(3).
               10  ACCOUNT-STATUS PIC X.
               10  ACCOUNT-BALANCE PIC 9(15).
               10  ACCOUNT-NAME PIC X(30).
               10  ACCOUNT-DATE PIC X(8).

       01  CONTROL-FIELDS.
           05  ACCOUNT-COUNT PIC 9(4) COMP-3 VALUE ZERO.
           05  ACCOUNT-INDEX PIC 9(4) COMP-3 VALUE ZERO.
           05  FOUND-INDEX PIC 9(4) COMP-3 VALUE ZERO.
           05  FOUND-FLAG PIC X VALUE "N".
           05  EOF-MASTER PIC X VALUE "N".
           05  EOF-TRANSACTION PIC X VALUE "N".
           05  PROCESS-COUNT PIC 9(6) VALUE ZERO.
           05  SUCCESS-COUNT PIC 9(6) VALUE ZERO.
           05  ERROR-COUNT PIC 9(6) VALUE ZERO.

       01  MASTER-PARSE-FIELDS.
           05  MASTER-ACCOUNT PIC X(10).
           05  MASTER-BRANCH PIC X(3).
           05  MASTER-STATUS PIC X.
           05  MASTER-BALANCE-TEXT PIC X(15).
           05  MASTER-NAME PIC X(30).
           05  MASTER-DATE PIC X(8).

       01  TRANSACTION-PARSE-FIELDS.
           05  TRANSACTION-TYPE PIC X(5).
           05  TRANSACTION-ACCOUNT PIC X(10).
           05  TRANSACTION-BRANCH PIC X(3).
           05  TRANSACTION-NAME PIC X(30).
           05  TRANSACTION-BALANCE-TEXT PIC X(15).
           05  TRANSACTION-DATE PIC X(8).

       01  REPORT-FIELDS.
           05  REPORT-LINE PIC X(120).
           05  REPORT-STATUS PIC X(10).
           05  REPORT-MESSAGE PIC X(80).

       PROCEDURE DIVISION.
       MAIN-PROCEDURE.
           PERFORM INITIALIZE-PROGRAM
           PERFORM LOAD-MASTER-FILE
           PERFORM PROCESS-TRANSACTION-FILE
           PERFORM WRITE-MASTER-FILE
           PERFORM WRITE-SUMMARY-REPORT
           PERFORM CLOSE-FILES
           STOP RUN.

       INITIALIZE-PROGRAM.
           MOVE "N" TO EOF-MASTER EOF-TRANSACTION
           MOVE ZERO TO ACCOUNT-COUNT PROCESS-COUNT SUCCESS-COUNT
               ERROR-COUNT
           OPEN INPUT MASTER-FILE
                INPUT TRANSACTION-FILE
                OUTPUT MASTER-OUTPUT REPORT-FILE
           MOVE "ACCOUNT OPEN/CLOSE PROCESS START"
               TO REPORT-RECORD
           WRITE REPORT-RECORD.

       LOAD-MASTER-FILE.
           PERFORM UNTIL EOF-MASTER = "Y"
               READ MASTER-FILE
                   AT END
                       MOVE "Y" TO EOF-MASTER
                   NOT AT END
                       IF MASTER-RECORD NOT = SPACES
                           PERFORM PARSE-MASTER-RECORD
                           PERFORM STORE-MASTER-RECORD
                       END-IF
               END-READ
           END-PERFORM.

       PARSE-MASTER-RECORD.
           MOVE SPACES TO MASTER-ACCOUNT MASTER-BRANCH MASTER-STATUS
               MASTER-BALANCE-TEXT MASTER-NAME MASTER-DATE
           UNSTRING MASTER-RECORD
               DELIMITED BY "|"
               INTO MASTER-ACCOUNT
                    MASTER-BRANCH
                    MASTER-STATUS
                    MASTER-BALANCE-TEXT
                    MASTER-NAME
                    MASTER-DATE
           END-UNSTRING

           IF MASTER-BALANCE-TEXT = SPACES
               MOVE "000000000000000" TO MASTER-BALANCE-TEXT
           END-IF
           IF MASTER-ACCOUNT = SPACES
               MOVE "          " TO MASTER-ACCOUNT
           END-IF.

       STORE-MASTER-RECORD.
           ADD 1 TO ACCOUNT-COUNT
           IF ACCOUNT-COUNT > 1000
               DISPLAY "口座マスター件数が上限を超えました"
               MOVE 1000 TO ACCOUNT-COUNT
           ELSE
               MOVE MASTER-ACCOUNT TO
                   ACCOUNT-NUMBER(ACCOUNT-COUNT)
               MOVE MASTER-BRANCH TO
                   ACCOUNT-BRANCH(ACCOUNT-COUNT)
               MOVE MASTER-STATUS TO
                   ACCOUNT-STATUS(ACCOUNT-COUNT)
               MOVE MASTER-BALANCE-TEXT TO
                   ACCOUNT-BALANCE(ACCOUNT-COUNT)
               MOVE MASTER-NAME TO
                   ACCOUNT-NAME(ACCOUNT-COUNT)
               MOVE MASTER-DATE TO
                   ACCOUNT-DATE(ACCOUNT-COUNT)
           END-IF.

       PROCESS-TRANSACTION-FILE.
           PERFORM UNTIL EOF-TRANSACTION = "Y"
               READ TRANSACTION-FILE
                   AT END
                       MOVE "Y" TO EOF-TRANSACTION
                   NOT AT END
                       IF TRANSACTION-RECORD NOT = SPACES
                           ADD 1 TO PROCESS-COUNT
                           PERFORM PARSE-TRANSACTION-RECORD
                           PERFORM DISPATCH-TRANSACTION
                       END-IF
               END-READ
           END-PERFORM.

       PARSE-TRANSACTION-RECORD.
           MOVE SPACES TO TRANSACTION-TYPE
               TRANSACTION-ACCOUNT TRANSACTION-BRANCH
               TRANSACTION-NAME TRANSACTION-BALANCE-TEXT
               TRANSACTION-DATE
           UNSTRING TRANSACTION-RECORD
               DELIMITED BY "|"
               INTO TRANSACTION-TYPE
                    TRANSACTION-ACCOUNT
                    TRANSACTION-BRANCH
                    TRANSACTION-NAME
                    TRANSACTION-BALANCE-TEXT
                    TRANSACTION-DATE
           END-UNSTRING

           IF TRANSACTION-BALANCE-TEXT = SPACES
               MOVE "000000000000000" TO TRANSACTION-BALANCE-TEXT
           END-IF.

       DISPATCH-TRANSACTION.
           MOVE "N" TO FOUND-FLAG
           MOVE ZERO TO FOUND-INDEX
           PERFORM VARYING ACCOUNT-INDEX FROM 1 BY 1
               UNTIL ACCOUNT-INDEX > ACCOUNT-COUNT
                   IF ACCOUNT-NUMBER(ACCOUNT-INDEX)
                       = TRANSACTION-ACCOUNT
                       MOVE "Y" TO FOUND-FLAG
                       MOVE ACCOUNT-INDEX TO FOUND-INDEX
                   END-IF
           END-PERFORM

           IF TRANSACTION-TYPE = "OPEN"
               PERFORM OPEN-ACCOUNT
           ELSE
               IF TRANSACTION-TYPE = "CLOSE"
                   PERFORM CLOSE-ACCOUNT
               ELSE
                   PERFORM WRITE-ERROR-REPORT
               END-IF
           END-IF.

       OPEN-ACCOUNT.
           IF FOUND-FLAG = "Y"
               MOVE "口座番号が既に存在します" TO REPORT-MESSAGE
               MOVE "ERROR" TO REPORT-STATUS
               PERFORM WRITE-REPORT-LINE
           ELSE
               IF ACCOUNT-COUNT >= 1000
                   MOVE "口座マスター件数の上限を超えました"
                       TO REPORT-MESSAGE
                   MOVE "ERROR" TO REPORT-STATUS
                   PERFORM WRITE-REPORT-LINE
               ELSE
                   ADD 1 TO ACCOUNT-COUNT
                   MOVE TRANSACTION-ACCOUNT TO
                       ACCOUNT-NUMBER(ACCOUNT-COUNT)
                   MOVE TRANSACTION-BRANCH TO
                       ACCOUNT-BRANCH(ACCOUNT-COUNT)
                   MOVE "A" TO ACCOUNT-STATUS(ACCOUNT-COUNT)
                   MOVE TRANSACTION-BALANCE-TEXT TO
                       ACCOUNT-BALANCE(ACCOUNT-COUNT)
                   MOVE TRANSACTION-NAME TO
                       ACCOUNT-NAME(ACCOUNT-COUNT)
                   MOVE TRANSACTION-DATE TO
                       ACCOUNT-DATE(ACCOUNT-COUNT)
                   ADD 1 TO SUCCESS-COUNT
                   MOVE "口座を開設しました" TO REPORT-MESSAGE
                   MOVE "SUCCESS" TO REPORT-STATUS
                   PERFORM WRITE-REPORT-LINE
               END-IF
           END-IF.

       CLOSE-ACCOUNT.
           IF FOUND-FLAG = "N"
               MOVE "口座番号が存在しません" TO REPORT-MESSAGE
               MOVE "ERROR" TO REPORT-STATUS
               PERFORM WRITE-REPORT-LINE
           ELSE
               IF ACCOUNT-STATUS(FOUND-INDEX) = "C"
                   MOVE "口座は既に解約済みです" TO REPORT-MESSAGE
                   MOVE "ERROR" TO REPORT-STATUS
                   PERFORM WRITE-REPORT-LINE
               ELSE
                   IF ACCOUNT-BALANCE(FOUND-INDEX) NOT = ZERO
                       MOVE "残高があるため解約できません"
                           TO REPORT-MESSAGE
                       MOVE "ERROR" TO REPORT-STATUS
                       PERFORM WRITE-REPORT-LINE
                   ELSE
                       MOVE "C" TO ACCOUNT-STATUS(FOUND-INDEX)
                       MOVE TRANSACTION-DATE TO
                           ACCOUNT-DATE(FOUND-INDEX)
                       ADD 1 TO SUCCESS-COUNT
                       MOVE "口座を解約しました" TO REPORT-MESSAGE
                       MOVE "SUCCESS" TO REPORT-STATUS
                       PERFORM WRITE-REPORT-LINE
                   END-IF
               END-IF
           END-IF.

       WRITE-ERROR-REPORT.
           MOVE "処理区分がOPEN/CLOSEではありません"
               TO REPORT-MESSAGE
           MOVE "ERROR" TO REPORT-STATUS
           PERFORM WRITE-REPORT-LINE.

       WRITE-REPORT-LINE.
           IF REPORT-STATUS = "ERROR"
               ADD 1 TO ERROR-COUNT
           END-IF
           STRING
               REPORT-STATUS DELIMITED BY SPACE
               "|"
               TRANSACTION-TYPE DELIMITED BY SPACE
               "|"
               TRANSACTION-ACCOUNT DELIMITED BY SPACE
               "|"
               REPORT-MESSAGE DELIMITED BY SIZE
               INTO REPORT-LINE
           END-STRING
           MOVE REPORT-LINE TO REPORT-RECORD
           WRITE REPORT-RECORD
           MOVE SPACES TO REPORT-LINE.

       WRITE-MASTER-FILE.
           PERFORM VARYING ACCOUNT-INDEX FROM 1 BY 1
               UNTIL ACCOUNT-INDEX > ACCOUNT-COUNT
                   STRING
                       ACCOUNT-NUMBER(ACCOUNT-INDEX) DELIMITED BY SIZE
                       "|" DELIMITED BY SIZE
                       ACCOUNT-BRANCH(ACCOUNT-INDEX) DELIMITED BY SIZE
                       "|" DELIMITED BY SIZE
                       ACCOUNT-STATUS(ACCOUNT-INDEX) DELIMITED BY SIZE
                       "|" DELIMITED BY SIZE
                       ACCOUNT-BALANCE(ACCOUNT-INDEX) DELIMITED BY SIZE
                       "|" DELIMITED BY SIZE
                       ACCOUNT-NAME(ACCOUNT-INDEX) DELIMITED BY SIZE
                       "|" DELIMITED BY SIZE
                       ACCOUNT-DATE(ACCOUNT-INDEX) DELIMITED BY SIZE
                       INTO MASTER-OUTPUT-RECORD
                   END-STRING
                   WRITE MASTER-OUTPUT-RECORD
                   MOVE SPACES TO MASTER-OUTPUT-RECORD
           END-PERFORM.

       WRITE-SUMMARY-REPORT.
           MOVE SPACES TO REPORT-LINE
           STRING
               "SUMMARY"
               "|PROCESS="
               PROCESS-COUNT
               "|SUCCESS="
               SUCCESS-COUNT
               "|ERROR="
               ERROR-COUNT
               INTO REPORT-LINE
           END-STRING
           MOVE REPORT-LINE TO REPORT-RECORD
           WRITE REPORT-RECORD.

       CLOSE-FILES.
           CLOSE MASTER-FILE TRANSACTION-FILE
               MASTER-OUTPUT REPORT-FILE.
