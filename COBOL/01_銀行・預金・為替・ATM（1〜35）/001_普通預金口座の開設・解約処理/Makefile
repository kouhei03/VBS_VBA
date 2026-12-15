PROGRAM = account_open_close
SOURCE = ACCOUNT_OPEN_CLOSE.cbl

.PHONY: all run clean

all:
	cobc -x -free -o $(PROGRAM) $(SOURCE)

run: all
	./$(PROGRAM)

clean:
	rm -f $(PROGRAM) account_master_output.dat account_process_report.dat
