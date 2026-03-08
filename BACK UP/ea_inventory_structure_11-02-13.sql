# SQL Manager 2005 Lite for MySQL 3.7.6.2
# ---------------------------------------
# Host     : localhost
# Port     : 3306
# Database : ea_inventory


SET FOREIGN_KEY_CHECKS=0;

DROP DATABASE IF EXISTS `ea_inventory`;

CREATE DATABASE `ea_inventory`
    CHARACTER SET 'latin1'
    COLLATE 'latin1_swedish_ci';

USE `ea_inventory`;

#
# Structure for the `user` table : 
#

DROP TABLE IF EXISTS `user`;

CREATE TABLE `user` (
  `user_name` char(5) NOT NULL,
  `password` char(6) NOT NULL,
  `user_type` char(5) NOT NULL,
  `initial` char(2) NOT NULL,
  PRIMARY KEY  (`user_name`),
  KEY `initial` (`initial`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `book_in` table : 
#

DROP TABLE IF EXISTS `book_in`;

CREATE TABLE `book_in` (
  `no_book_in` char(12) NOT NULL,
  `book_in` varchar(12) default NULL,
  `date_book_in` date default NULL,
  `time_book_in` time default NULL,
  `supplier` varchar(100) NOT NULL,
  `no_po` varchar(12) default NULL,
  `remark` varchar(50) default NULL,
  `initial` char(2) NOT NULL,
  PRIMARY KEY  (`no_book_in`),
  KEY `initial` (`initial`),
  KEY `supplier_no` (`supplier`),
  CONSTRAINT `book_in_user` FOREIGN KEY (`initial`) REFERENCES `user` (`initial`) ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `book_out` table : 
#

DROP TABLE IF EXISTS `book_out`;

CREATE TABLE `book_out` (
  `no_book_out` char(12) NOT NULL,
  `book_out` varchar(12) default NULL,
  `date_book_out` date NOT NULL,
  `time_book_out` time default NULL,
  `customer` varchar(100) NOT NULL,
  `no_po` varchar(12) default NULL,
  `del_note_type` varchar(20) NOT NULL,
  `remark` varchar(50) default NULL,
  `initial` char(2) NOT NULL,
  PRIMARY KEY  (`no_book_out`),
  KEY `initial` (`initial`),
  KEY `customer_no` (`customer`),
  CONSTRAINT `book_out_user` FOREIGN KEY (`initial`) REFERENCES `user` (`initial`) ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `customer_contract` table : 
#

DROP TABLE IF EXISTS `customer_contract`;

CREATE TABLE `customer_contract` (
  `no_po` varchar(20) NOT NULL,
  `customer_name` varchar(100) NOT NULL,
  `contract_type` varchar(20) NOT NULL,
  `date_sent` date default NULL,
  `remark` varchar(100) default NULL,
  PRIMARY KEY  (`no_po`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `parts` table : 
#

DROP TABLE IF EXISTS `parts`;

CREATE TABLE `parts` (
  `part_no` varchar(10) NOT NULL,
  `res_pn` varchar(15) default NULL,
  `description` varchar(100) NOT NULL,
  `type` varchar(20) default NULL,
  `manufacturer` varchar(20) default NULL,
  `location` varchar(20) default NULL,
  `engine_type` varchar(20) default NULL,
  `min_stock` int(10) NOT NULL,
  `stock` int(10) NOT NULL,
  `remark` varchar(100) default NULL,
  `initial` char(2) NOT NULL,
  PRIMARY KEY  (`part_no`),
  KEY `initial` (`initial`),
  CONSTRAINT `parts_user` FOREIGN KEY (`initial`) REFERENCES `user` (`initial`) ON DELETE NO ACTION ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `d_book_in` table : 
#

DROP TABLE IF EXISTS `d_book_in`;

CREATE TABLE `d_book_in` (
  `no_book_in` char(12) NOT NULL,
  `part_no` varchar(10) NOT NULL,
  `qty_book_in` int(10) NOT NULL,
  KEY `d_book_in_parts` (`part_no`),
  KEY `d_book_in_book_in` (`no_book_in`),
  CONSTRAINT `d_book_in_book_in` FOREIGN KEY (`no_book_in`) REFERENCES `book_in` (`no_book_in`) ON UPDATE CASCADE,
  CONSTRAINT `d_book_in_parts` FOREIGN KEY (`part_no`) REFERENCES `parts` (`part_no`) ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

CREATE TRIGGER `d_book_in_after_ins_tr` AFTER INSERT ON `d_book_in`
  FOR EACH ROW
BEGIN
     update parts set stock=stock+new.qty_book_in where part_no=new.part_no;
END;

CREATE TRIGGER `d_book_in_after_upd_tr` AFTER UPDATE ON `d_book_in`
  FOR EACH ROW
BEGIN
     update parts set stock = (stock-old.qty_book_in)+new.qty_book_in where part_no = new.part_no;
END;

CREATE TRIGGER `d_book_in_after_del_tr` AFTER DELETE ON `d_book_in`
  FOR EACH ROW
BEGIN
     update parts set stock=stock-old.qty_book_in where part_no=old.part_no;
END;

#
# Structure for the `d_book_out` table : 
#

DROP TABLE IF EXISTS `d_book_out`;

CREATE TABLE `d_book_out` (
  `no_book_out` char(12) NOT NULL,
  `part_no` varchar(10) NOT NULL,
  `qty_book_out` int(10) NOT NULL,
  KEY `part_no` (`part_no`),
  KEY `d_book_out_book_out` (`no_book_out`),
  CONSTRAINT `d_book_out_book_out` FOREIGN KEY (`no_book_out`) REFERENCES `book_out` (`no_book_out`) ON UPDATE CASCADE,
  CONSTRAINT `d_book_out_parts` FOREIGN KEY (`part_no`) REFERENCES `parts` (`part_no`) ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

CREATE TRIGGER `d_book_out_after_ins_tr` AFTER INSERT ON `d_book_out`
  FOR EACH ROW
BEGIN
     update parts set stock=stock-new.qty_book_out where part_no=new.part_no;
END;

CREATE TRIGGER `d_book_out_after_upd_tr` AFTER UPDATE ON `d_book_out`
  FOR EACH ROW
BEGIN
     update parts set stock = (stock+old.qty_book_out)-new.qty_book_out where part_no = new.part_no;
END;

CREATE TRIGGER `d_book_out_after_del_tr` AFTER DELETE ON `d_book_out`
  FOR EACH ROW
BEGIN
     update parts set stock=stock+old.qty_book_out where part_no=old.part_no;
END;

#
# Structure for the `return_parts` table : 
#

DROP TABLE IF EXISTS `return_parts`;

CREATE TABLE `return_parts` (
  `no_return_parts` char(12) NOT NULL,
  `return_parts` varchar(12) default NULL,
  `date_return_parts` date NOT NULL,
  `time_return_parts` time default NULL,
  `customer` varchar(100) NOT NULL,
  `no_po` varchar(12) default NULL,
  `remark` varchar(50) default NULL,
  `initial` char(2) NOT NULL,
  PRIMARY KEY  (`no_return_parts`),
  KEY `return_parts_customer` (`customer`),
  KEY `initial` (`initial`),
  CONSTRAINT `return_parts_user` FOREIGN KEY (`initial`) REFERENCES `user` (`initial`) ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `d_return_parts` table : 
#

DROP TABLE IF EXISTS `d_return_parts`;

CREATE TABLE `d_return_parts` (
  `no_return_parts` char(12) NOT NULL,
  `part_no` varchar(10) NOT NULL,
  `qty_return_parts` int(10) NOT NULL,
  KEY `part_no` (`part_no`),
  KEY `d_return_parts_return_parts` (`no_return_parts`),
  CONSTRAINT `d_return_parts_parts` FOREIGN KEY (`part_no`) REFERENCES `parts` (`part_no`) ON UPDATE CASCADE,
  CONSTRAINT `d_return_parts_return_parts` FOREIGN KEY (`no_return_parts`) REFERENCES `return_parts` (`no_return_parts`) ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

CREATE TRIGGER `d_return_parts_after_ins_tr` AFTER INSERT ON `d_return_parts`
  FOR EACH ROW
BEGIN
     update parts set stock=stock+new.qty_return_parts where part_no=new.part_no;
END;

CREATE TRIGGER `d_return_parts_after_upd_tr` AFTER UPDATE ON `d_return_parts`
  FOR EACH ROW
BEGIN
     update parts set stock = (stock-old.qty_return_parts)+new.qty_return_parts where part_no = new.part_no;
END;

CREATE TRIGGER `d_return_parts_after_del_tr` AFTER DELETE ON `d_return_parts`
  FOR EACH ROW
BEGIN
     update parts set stock=stock-old.qty_return_parts where part_no=old.part_no;
END;

#
# Structure for the `reservation` table : 
#

DROP TABLE IF EXISTS `reservation`;

CREATE TABLE `reservation` (
  `No_Reservation` char(12) default NULL,
  `Reserved_By` varchar(50) default NULL,
  `part_no` varchar(10) default NULL,
  `Qty_Reserved` int(10) default NULL,
  `For_Customer` varchar(50) default NULL,
  `Input_By` varchar(50) default NULL,
  `Initial` char(2) default NULL,
  KEY `part_no` (`part_no`),
  KEY `initial` (`Initial`),
  CONSTRAINT `reservation_fk` FOREIGN KEY (`part_no`) REFERENCES `parts` (`part_no`) ON DELETE CASCADE ON UPDATE CASCADE
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `temp_book_in` table : 
#

DROP TABLE IF EXISTS `temp_book_in`;

CREATE TABLE `temp_book_in` (
  `Qty_Book_In` int(10) default NULL,
  `Part_Number` varchar(10) default NULL,
  `Res P/N` varchar(15) default NULL,
  `Description` varchar(100) default NULL,
  `Type` varchar(20) default NULL,
  `Made By` varchar(20) default NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `temp_book_out` table : 
#

DROP TABLE IF EXISTS `temp_book_out`;

CREATE TABLE `temp_book_out` (
  `Qty_Book_Out` int(10) default NULL,
  `Part_Number` varchar(10) default NULL,
  `Res P/N` varchar(15) default NULL,
  `Description` varchar(100) default NULL,
  `Type` varchar(20) default NULL,
  `Made By` varchar(20) default NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `temp_delete_book_in` table : 
#

DROP TABLE IF EXISTS `temp_delete_book_in`;

CREATE TABLE `temp_delete_book_in` (
  `Part_Number` varchar(10) default NULL,
  `Qty_Book_In` int(10) default NULL,
  `Res P/N` varchar(15) default NULL,
  `Description` varchar(100) default NULL,
  `Type` varchar(20) default NULL,
  `Made By` varchar(20) default NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `temp_delete_book_out` table : 
#

DROP TABLE IF EXISTS `temp_delete_book_out`;

CREATE TABLE `temp_delete_book_out` (
  `Part_Number` varchar(10) default NULL,
  `Qty_Book_Out` int(10) default NULL,
  `Res P/N` varchar(15) default NULL,
  `Description` varchar(100) default NULL,
  `Type` varchar(20) default NULL,
  `Made By` varchar(20) default NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `temp_delete_return_parts` table : 
#

DROP TABLE IF EXISTS `temp_delete_return_parts`;

CREATE TABLE `temp_delete_return_parts` (
  `Part_Number` varchar(10) default NULL,
  `Qty_Return_Parts` int(10) default NULL,
  `Res P/N` varchar(15) default NULL,
  `Description` varchar(100) default NULL,
  `Type` varchar(20) default NULL,
  `Made By` varchar(20) default NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `temp_return_parts` table : 
#

DROP TABLE IF EXISTS `temp_return_parts`;

CREATE TABLE `temp_return_parts` (
  `Qty_Return_Parts` int(10) default NULL,
  `Part_Number` varchar(10) default NULL,
  `Res P/N` varchar(15) default NULL,
  `Description` varchar(100) default NULL,
  `Type` varchar(20) default NULL,
  `Made By` varchar(20) default NULL
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Structure for the `updated_parts` table : 
#

DROP TABLE IF EXISTS `updated_parts`;

CREATE TABLE `updated_parts` (
  `no_update` char(12) NOT NULL,
  `date_update` date NOT NULL,
  `part_no` varchar(10) NOT NULL,
  `initial` char(2) NOT NULL,
  `remark` varchar(12) NOT NULL,
  PRIMARY KEY  (`no_update`)
) ENGINE=InnoDB DEFAULT CHARSET=latin1;

#
# Definition for the `proc_delete_book_in` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_book_in`;

CREATE PROCEDURE `proc_delete_book_in`(IN noi CHAR(12))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from d_book_in where no_book_in=noi;
     delete from book_in where no_book_in=noi;
     select 'Book In Data Successfuly Deleted! Stock Data Has been Updated!';
END;

#
# Definition for the `proc_delete_book_in_part` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_book_in_part`;

CREATE PROCEDURE `proc_delete_book_in_part`(IN noi CHAR(12), IN pn VARCHAR(10))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from d_book_in where no_book_in=noi and part_no = pn;
     delete from temp_delete_book_in;
     select 'Book In Data Part Successfuly Deleted! Stock Data Has been Updated!';
END;

#
# Definition for the `proc_delete_book_out` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_book_out`;

CREATE PROCEDURE `proc_delete_book_out`(IN noo CHAR(12))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from d_book_out where no_book_out=noo;
     delete from book_out where no_book_out=noo;
     select 'Book Out Data Successfuly Deleted! Stock Data Has been Updated!';
END;

#
# Definition for the `proc_delete_book_out_part` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_book_out_part`;

CREATE PROCEDURE `proc_delete_book_out_part`(IN noo CHAR(12), IN pn VARCHAR(10))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from d_book_out where no_book_out=noo and part_no = pn;
     delete from temp_delete_book_out;
     select 'Book Out Data Part Successfuly Deleted! Stock Data Has been Updated!';
END;

#
# Definition for the `proc_delete_customer` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_customer`;

CREATE PROCEDURE `proc_delete_customer`(IN cno CHAR(12))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare continue handler for 1451 set kosong = 1;
     delete from customer where customer_no=cno;
     if kosong = 1 then
        select 'Cannot Delete Customer Data!';
        else
            select 'Customer Data Successfully Deleted!';
     end if;
END;

#
# Definition for the `proc_delete_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_parts`;

CREATE PROCEDURE `proc_delete_parts`(IN partno VARCHAR(10))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare continue handler for 1451 set kosong = 1;
     delete from parts where part_no=partno;
     if kosong = 1 then
        select 'Cannot Delete Parts Data, still used in Transaction Data!';
        else
            select 'Parts Data Successfully Deleted!';
     end if;
END;

#
# Definition for the `proc_delete_reservation` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_reservation`;

CREATE PROCEDURE `proc_delete_reservation`(IN rno CHAR(12))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare continue handler for 1451 set kosong = 1;
     delete from reservation where no_reservation=rno;
     if kosong = 1 then
        select 'Cannot Delete Reservation Data!';
        else
            select 'Reservation Data Successfully Deleted!';
     end if;
END;

#
# Definition for the `proc_delete_return_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_return_parts`;

CREATE PROCEDURE `proc_delete_return_parts`(IN nor CHAR(12))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from d_return_parts where no_return_parts=nor;
     delete from return_parts where no_return_parts=nor;
     select 'Return Parts Data Successfuly Deleted! Stock Data Has been Updated!';
END;

#
# Definition for the `proc_delete_return_parts_part` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_return_parts_part`;

CREATE PROCEDURE `proc_delete_return_parts_part`(IN nor CHAR(12), IN pn VARCHAR(10))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from d_return_parts where no_return_parts=nor and part_no = pn;
     delete from temp_delete_return_parts;
     select 'Return Parts Data Successfuly Deleted! Stock Data Has been Updated!';
END;

#
# Definition for the `proc_delete_supplier` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_supplier`;

CREATE PROCEDURE `proc_delete_supplier`(IN sno CHAR(12))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare continue handler for 1451 set kosong = 1;
     delete from supplier where supplier_no=sno;
     if kosong = 1 then
        select 'Cannot Delete Supplier Data!';
        else
            select 'Supplier Data Successfully Deleted!';
     end if;
END;

#
# Definition for the `proc_delete_temp_book_in` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_temp_book_in`;

CREATE PROCEDURE `proc_delete_temp_book_in`()
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from temp_book_in;
     select 'DELETED';
END;

#
# Definition for the `proc_delete_temp_book_out` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_temp_book_out`;

CREATE PROCEDURE `proc_delete_temp_book_out`()
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from temp_book_out;
     select 'DELETED';
END;

#
# Definition for the `proc_delete_temp_delete_book_in` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_temp_delete_book_in`;

CREATE PROCEDURE `proc_delete_temp_delete_book_in`()
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from temp_delete_book_in;
     select 'DELETED';
END;

#
# Definition for the `proc_delete_temp_delete_book_out` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_temp_delete_book_out`;

CREATE PROCEDURE `proc_delete_temp_delete_book_out`()
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from temp_delete_book_out;
     select 'DELETED';
END;

#
# Definition for the `proc_delete_temp_delete_return_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_temp_delete_return_parts`;

CREATE PROCEDURE `proc_delete_temp_delete_return_parts`()
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from temp_delete_return_parts;
     select 'DELETED';
END;

#
# Definition for the `proc_delete_temp_return_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_temp_return_parts`;

CREATE PROCEDURE `proc_delete_temp_return_parts`()
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     delete from temp_return_parts;
     select 'DELETED';
END;

#
# Definition for the `proc_delete_user` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_delete_user`;

CREATE PROCEDURE `proc_delete_user`(IN uname CHAR(5))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare continue handler for 1451 set kosong = 1;
     delete from user where user_name=uname;
     if kosong = 1 then
        select 'Cannot Delete User Data!';
        else
            select 'User Data Successfully Deleted!';
     end if;
END;

#
# Definition for the `proc_insert_book_in` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_book_in`;

CREATE PROCEDURE `proc_insert_book_in`(IN noi CHAR(12), IN i VARCHAR(12), IN supp VARCHAR(100), IN po VARCHAR(12), IN rem VARCHAR(50), IN ini CHAR(2))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_book_in from
             book_in where no_book_in=noi;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        insert into book_in values(noi, i, curdate(), curtime(), supp, po, rem, ini);
        insert into d_book_in(select noi, Part_Number, Qty_Book_In from temp_book_in);
        delete from temp_book_in;
        select 'Book In Data Successfully Saved!';
        else
            select 'Book In Data Already Exist!';
     end if;
END;

#
# Definition for the `proc_insert_book_out` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_book_out`;

CREATE PROCEDURE `proc_insert_book_out`(IN noo CHAR(12), IN o VARCHAR(12), IN cust VARCHAR(100), IN po VARCHAR(12), IN tp VARCHAR(20), IN rem VARCHAR(50), IN ini CHAR(2))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_book_out from
             book_out where no_book_out=noo;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        insert into book_out values(noo, o, curdate(), curtime(), cust, po, tp, rem, ini);
        insert into d_book_out(select noo, Part_Number, Qty_Book_Out from temp_book_out);
        delete from temp_book_out;
        select 'Book Out Data Successfully Saved!';
        else
            select 'Book Out Data Already Exist!';
     end if;
END;

#
# Definition for the `proc_insert_customer` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_customer`;

CREATE PROCEDURE `proc_insert_customer`(IN cno CHAR(12), IN cname VARCHAR(50), IN cadd VARCHAR(100), IN attn VARCHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select customer_no from
             customer where customer_no=cno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        insert into customer values(cno, cname, cadd, attn);
        select 'Customer Data Successfully Saved!';
        else
            select 'Customer Data already Exists!';
     end if;
END;

#
# Definition for the `proc_insert_customer_contract` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_customer_contract`;

CREATE PROCEDURE `proc_insert_customer_contract`(IN n VARCHAR(12), IN c VARCHAR(100), IN t VARCHAR(20), IN r VARCHAR(100))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     INSERT INTO customer_contract (no_po, customer_name, contract_type, date_sent, remark) VALUES (n, c, t, curdate(), r);
     select ('Customer Contract has been added');
END;

#
# Definition for the `proc_insert_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_parts`;

CREATE PROCEDURE `proc_insert_parts`(IN partno VARCHAR(10), IN respn VARCHAR(15), IN des VARCHAR(100), IN tipe VARCHAR(20), IN manufac VARCHAR(20), IN loc VARCHAR(20), IN entype VARCHAR(20), IN minst INTEGER(10), IN st INTEGER(10), IN rem VARCHAR(100), IN ini CHAR(2), IN updaten CHAR(12), IN updated DATETIME)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kd varchar(10);
     declare cr cursor for select part_no from
             parts where part_no=partno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kd;
     close cr;
     if kosong = 1 then
        insert into parts values(partno, respn, des, tipe, manufac, loc, entype, minst, st, rem, ini);
        insert into updated_parts values(updaten, updated, partno, ini, 'ADD NEW');
        select 'Parts Successfully Saved!';
        else
            select 'Parts already Exists!';
     end if;
END;

#
# Definition for the `proc_insert_reservation` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_reservation`;

CREATE PROCEDURE `proc_insert_reservation`(IN rno CHAR(12), IN rby VARCHAR(50), IN pn VARCHAR(10), IN qr INTEGER(10), IN fc VARCHAR(50), IN iby VARCHAR(50), ini CHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_reservation from
             reservation where no_reservation=rno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        insert into reservation values(rno, rby, pn, qr, fc, iby, ini);
        select 'Reservation Data Successfully Saved!';
        else
            select 'Reservation Data already Exists!';
     end if;
END;

#
# Definition for the `proc_insert_return_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_return_parts`;

CREATE PROCEDURE `proc_insert_return_parts`(IN nor CHAR(12), IN r VARCHAR(12), IN cust VARCHAR(100), IN po VARCHAR(12), IN rem VARCHAR(50), IN ini CHAR(2))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_return_parts from
             return_parts where no_return_parts=nor;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        insert into return_parts values(nor, r, curdate(), curtime(), cust, po, rem, ini);
        insert into d_return_parts(select nor, Part_Number, Qty_Return_Parts from temp_return_parts);
        delete from temp_return_parts;
        select 'Return Parts Data Successfully Saved!';
        else
            select 'Return Parts Data Already Exist!';
     end if;
END;

#
# Definition for the `proc_insert_supplier` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_supplier`;

CREATE PROCEDURE `proc_insert_supplier`(IN sno CHAR(12), IN sname VARCHAR(50), IN sadd VARCHAR(100), IN send VARCHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select supplier_no from
             supplier where supplier_no=sno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        insert into supplier values(sno, sname, sadd, send);
        select 'Supplier Data Successfully Saved!';
        else
            select 'Supplier Data already Exists!';
     end if;
END;

#
# Definition for the `proc_insert_user` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_insert_user`;

CREATE PROCEDURE `proc_insert_user`(IN uname CHAR(5), IN pass CHAR(6), IN utype CHAR(5), IN ini CHAR(2))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(5);
     declare cr cursor for select user_name from
             user where user_name=uname;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        insert into user values(uname, pass, utype, ini);
        select 'User Name Successfully Saved!';
        else
            select 'User Name already Exists!';
     end if;
END;

#
# Definition for the `proc_new_customer_no` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_customer_no`;

CREATE PROCEDURE `proc_new_customer_no`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare cno char(14);
     declare cur cursor for select max(customer_no) from customer where
             customer_no like concat('C',kode,'%');
     open cur;
     fetch cur into cno;
     close cur;
     if cno is null then
        set cno=concat('C',kode,'001');
     else
           set cno=concat('C',kode,'00',substring(cno,10,3)+1);
           set cno = concat(cno);
           if length(cno) = 13 then
              set cno= concat(substring(cno,1,10),substring(cno,12,2));
              set cno = concat(cno);
              else
                 if length(cno) = 14 then
                 set cno= concat(substring(cno,1,9),substring(cno,12,3));
                 set cno = concat(cno);
                 end if;
           end if;
     end if;
     select cno;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_new_no_adjust_in` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_no_adjust_in`;

CREATE PROCEDURE `proc_new_no_adjust_in`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare pno char(14);
     declare cur cursor for select max(no_adjust_in) from adjust_in where
             no_adjust_in like concat('P',kode,'%');
     open cur;
     fetch cur into pno;
     close cur;
     if pno is null then
        set pno=concat('P',kode,'001');
     else
           set pno=concat('P',kode,'00',substring(pno,10,3)+1);
           set pno = concat(pno);
           if length(pno) = 13 then
              set pno= concat(substring(pno,1,10),substring(pno,12,2));
              set pno = concat(pno);
              else
                 if length(pno) = 14 then
                 set pno= concat(substring(pno,1,9),substring(pno,12,3));
                 set pno = concat(pno);
                 end if;
           end if;
     end if;
     select pno;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_new_no_adjust_out` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_no_adjust_out`;

CREATE PROCEDURE `proc_new_no_adjust_out`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare mno char(14);
     declare cur cursor for select max(adjust_out_no) from adjust_out where
             adjust_out_no like concat('M',kode,'%');
     open cur;
     fetch cur into mno;
     close cur;
     if mno is null then
        set mno=concat('M',kode,'001');
     else
           set mno=concat('M',kode,'00',substring(mno,10,3)+1);
           set mno = concat(mno);
           if length(mno) = 13 then
              set mno= concat(substring(mno,1,10),substring(mno,12,2));
              set mno = concat(mno);
              else
                 if length(mno) = 14 then
                 set mno= concat(substring(mno,1,9),substring(mno,12,3));
                 set mno = concat(mno);
                 end if;
           end if;
     end if;
     select mno;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_new_no_book_in` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_no_book_in`;

CREATE PROCEDURE `proc_new_no_book_in`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare ino char(14);
     declare cur cursor for select max(no_book_in) from book_in where
             no_book_in like concat('I',kode,'%');
     open cur;
     fetch cur into ino;
     close cur;
     if ino is null then
        set ino=concat('I',kode,'001');
     else
           set ino=concat('I',kode,'00',substring(ino,10,3)+1);
           set ino = concat(ino);
           if length(ino) = 13 then
              set ino= concat(substring(ino,1,10),substring(ino,12,2));
              set ino = concat(ino);
              else
                 if length(ino) = 14 then
                 set ino= concat(substring(ino,1,9),substring(ino,12,3));
                 set ino = concat(ino);
                 end if;
           end if;
     end if;
     select ino;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_new_no_book_out` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_no_book_out`;

CREATE PROCEDURE `proc_new_no_book_out`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare ono char(14);
     declare cur cursor for select max(no_book_out) from book_out where
             no_book_out like concat('O',kode,'%');
     open cur;
     fetch cur into ono;
     close cur;
     if ono is null then
        set ono=concat('O',kode,'001');
     else
           set ono=concat('O',kode,'00',substring(ono,10,3)+1);
           set ono = concat(ono);
           if length(ono) = 13 then
              set ono= concat(substring(ono,1,10),substring(ono,12,2));
              set ono = concat(ono);
              else
                 if length(ono) = 14 then
                 set ono= concat(substring(ono,1,9),substring(ono,12,3));
                 set ono = concat(ono);
                 end if;
           end if;
     end if;
     select ono;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_new_no_reservation` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_no_reservation`;

CREATE PROCEDURE `proc_new_no_reservation`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare sno char(14);
     declare cur cursor for select max(no_reservation) from reservation where
             no_reservation like concat('S',kode,'%');
     open cur;
     fetch cur into sno;
     close cur;
     if sno is null then
        set sno=concat('S',kode,'001');
     else
           set sno=concat('S',kode,'00',substring(sno,10,3)+1);
           set sno = concat(sno);
           if length(sno) = 13 then
              set sno= concat(substring(sno,1,10),substring(sno,12,2));
              set sno = concat(sno);
              else
                 if length(sno) = 14 then
                 set sno= concat(substring(sno,1,9),substring(sno,12,3));
                 set sno = concat(sno);
                 end if;
           end if;
     end if;
     select sno;
END;

#
# Definition for the `proc_new_no_return_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_no_return_parts`;

CREATE PROCEDURE `proc_new_no_return_parts`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare rno char(14);
     declare cur cursor for select max(no_return_parts) from return_parts where
             no_return_parts like concat('R',kode,'%');
     open cur;
     fetch cur into rno;
     close cur;
     if rno is null then
        set rno=concat('R',kode,'001');
     else
           set rno=concat('R',kode,'00',substring(rno,10,3)+1);
           set rno = concat(rno);
           if length(rno) = 13 then
              set rno= concat(substring(rno,1,10),substring(rno,12,2));
              set rno = concat(rno);
              else
                 if length(rno) = 14 then
                 set rno= concat(substring(rno,1,9),substring(rno,12,3));
                 set rno = concat(rno);
                 end if;
           end if;
     end if;
     select rno;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_new_no_update` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_no_update`;

CREATE PROCEDURE `proc_new_no_update`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare uno char(14);
     declare cur cursor for select max(no_update) from updated_parts where
             no_update like concat('U',kode,'%');
     open cur;
     fetch cur into uno;
     close cur;
     if uno is null then
        set uno=concat('U',kode,'001');
     else
           set uno=concat('U',kode,'00',substring(uno,10,3)+1);
           set uno = concat(uno);
           if length(uno) = 13 then
              set uno= concat(substring(uno,1,10),substring(uno,12,2));
              set uno = concat(uno);
              else
                 if length(uno) = 14 then
                 set uno= concat(substring(uno,1,9),substring(uno,12,3));
                 set uno = concat(uno);
                 end if;
           end if;
     end if;
     select uno;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_new_supplier_no` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_new_supplier_no`;

CREATE PROCEDURE `proc_new_supplier_no`(IN kode CHAR(8))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare sno char(14);
     declare cur cursor for select max(supplier_no) from supplier where
             supplier_no like concat('S',kode,'%');
     open cur;
     fetch cur into sno;
     close cur;
     if sno is null then
        set sno=concat('S',kode,'001');
     else
           set sno=concat('S',kode,'00',substring(sno,10,3)+1);
           set sno = concat(sno);
           if length(sno) = 13 then
              set sno= concat(substring(sno,1,10),substring(sno,12,2));
              set sno = concat(sno);
              else
                 if length(sno) = 14 then
                 set sno= concat(substring(sno,1,9),substring(sno,12,3));
                 set sno = concat(sno);
                 end if;
           end if;
     end if;
     select sno;
#     delete from temp_piutang;
END;

#
# Definition for the `proc_update_book_in` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_book_in`;

CREATE PROCEDURE `proc_update_book_in`(IN noi VARCHAR(12), IN bi VARCHAR(12), IN s VARCHAR(100), IN po VARCHAR(12), IN re VARCHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_book_in from
             book_in where no_book_in=noi;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'Book In Does Not Exists!';
        else
            update book_in set book_in=bi, supplier=s, no_po=po, remark=re where no_book_in=noi;
            insert into d_book_in(select noi, Part_Number, Qty_Book_In from temp_book_in);
            delete from temp_book_in;
            select 'Book In Data Already Updated!';
     end if;
END;

#
# Definition for the `proc_update_book_out` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_book_out`;

CREATE PROCEDURE `proc_update_book_out`(IN noo VARCHAR(12), IN bo VARCHAR(12), IN c VARCHAR(100), IN po VARCHAR(12), IN co VARCHAR(20), IN tp VARCHAR(20), IN re VARCHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_book_out from
             book_out where no_book_out=noo;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'Book Out Does Not Exists!';
        else
            update book_out set book_out=bo, customer=c, no_po=po, del_note_type=tp, remark=re where no_book_out=noo;
            insert into d_book_out(select noo, Part_Number, Qty_Book_Out from temp_book_out);
            delete from temp_book_out;
            select 'Book Out Data Already Updated!';
     end if;
END;

#
# Definition for the `proc_update_customer` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_customer`;

CREATE PROCEDURE `proc_update_customer`(IN cno CHAR(12), IN cname VARCHAR(50), IN cadd VARCHAR(100), IN attn VARCHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select customer_no from
             customer where customer_no=cno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'Customer Data is not Exist';
        else
            update customer set customer_name=cname, customer_address=cadd, attention_to=attn where customer_no=cno;
            select 'Customer Data has been Updated!';
     end if;
END;

#
# Definition for the `proc_update_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_parts`;

CREATE PROCEDURE `proc_update_parts`(IN partno VARCHAR(10), IN respn VARCHAR(15), IN des VARCHAR(100), IN tipe VARCHAR(20), IN manufac VARCHAR(20), IN loc VARCHAR(20), IN entype VARCHAR(20), IN minst INTEGER(10), IN rem VARCHAR(100), IN ini CHAR(2), IN updaten CHAR(12), IN updated DATETIME)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode varchar(10);
     declare cr cursor for select part_no from
             parts where part_no=partno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'Part is not Exist';
        else
            update parts set res_pn=respn, description=des, type=tipe, manufacturer=manufac, location=loc, engine_type=entype, min_stock=minst, remark=rem, initial=ini where part_no=partno;
            insert into updated_parts values(updaten, updated, partno, ini, 'UPDATE');
            select 'Part Data has been Updated!';
     end if;
END;

#
# Definition for the `proc_update_reservation` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_reservation`;

CREATE PROCEDURE `proc_update_reservation`(IN rno CHAR(12), IN rby VARCHAR(50), IN pn VARCHAR(10), IN qr INTEGER(10), IN fc VARCHAR(50), IN iby VARCHAR(50), IN ini CHAR(2))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_reservation from
             reservation where no_reservation=rno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'Reservation Data is not Exist';
        else
            update reservation set Reserved_By=rby, Part_Number=pn, Qty_Reserved=qr, For_Customer=fc, Input_By=iby, Initial=ini;
            select 'Reservation Data has been Updated!';
     end if;
END;

#
# Definition for the `proc_update_return_parts` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_return_parts`;

CREATE PROCEDURE `proc_update_return_parts`(IN nor VARCHAR(12), IN br VARCHAR(12), IN re VARCHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select no_return_parts from
             return_parts where no_return_parts=nor;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'Return Parts Does Not Exists!';
        else
            update return_parts set return_parts=br, remark=re where no_return_parts=nor;
            insert into d_return_parts(select nor, Part_Number, Qty_Return_Parts from temp_return_parts);
            delete from temp_return_parts;
            select 'Return Parts Data Already Updated!';
     end if;
END;

#
# Definition for the `proc_update_supplier` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_supplier`;

CREATE PROCEDURE `proc_update_supplier`(IN sno CHAR(12), IN sname VARCHAR(50), IN sadd VARCHAR(100), IN send VARCHAR(50))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(12);
     declare cr cursor for select supplier_no from
             supplier where supplier_no=sno;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'Supplier Data is not Exist';
        else
            update supplier set supplier_name=sname, supplier_address=sadd, sender=send where supplier_no=sno;
            select 'Supplier Data has been Updated!';
     end if;
END;

#
# Definition for the `proc_update_user` procedure : 
#

DROP PROCEDURE IF EXISTS `proc_update_user`;

CREATE PROCEDURE `proc_update_user`(IN uname CHAR(5), IN pass CHAR(6), IN utype CHAR(5), IN ini CHAR(2))
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
BEGIN
     declare kosong tinyint;
     declare kode char(5);
     declare cr cursor for select user_name from
             user where user_name=uname;
     declare continue handler for not found
             set kosong=1;
     open cr;
     fetch cr into kode;
     close cr;
     if kosong = 1 then
        select 'User Data is not Exist';
        else
            update user set password=pass, user_type=utype, initial=ini where user_name=uname;
            select 'User Data has been Updated!';
     end if;
END;

#
# Definition for the `func_description` function : 
#

DROP FUNCTION IF EXISTS `func_description`;

CREATE FUNCTION `func_description`(kd VARCHAR(10))
    RETURNS varchar(100)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare des varchar(100);
     declare cur cursor for select description from parts where part_no=kd;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into des;
     close cur;

     if kosong=true then
        return('Parts Unknown');
        else
            return(des);
     end if;
end;

#
# Definition for the `func_manufacturer` function : 
#

DROP FUNCTION IF EXISTS `func_manufacturer`;

CREATE FUNCTION `func_manufacturer`(kd VARCHAR(10))
    RETURNS varchar(20)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare man varchar(100);
     declare cur cursor for select manufacturer from parts where part_no=kd;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into man;
     close cur;

     if kosong=true then
        return('Parts Unknown');
        else
            return(man);
     end if;
end;

#
# Definition for the `func_qty_book_in` function : 
#

DROP FUNCTION IF EXISTS `func_qty_book_in`;

CREATE FUNCTION `func_qty_book_in`(noi VARCHAR(12), pn VARCHAR(10))
    RETURNS int(10)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare bi integer(10);
     declare cur cursor for select qty_book_in from d_book_in where no_book_in = noi and part_no = pn;
     declare continue handler for not found set kosong=true;
     open cur;
     fetch cur into bi;
     close cur;

     if kosong=true then
        return(0);
        else
            return(bi);
     end if;
end;

#
# Definition for the `func_qty_book_out` function : 
#

DROP FUNCTION IF EXISTS `func_qty_book_out`;

CREATE FUNCTION `func_qty_book_out`(kd VARCHAR(10), cust VARCHAR(100), po VARCHAR(12))
    RETURNS int(10)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare bo integer(10);
     declare cur cursor for select sum(qty_book_out) from d_book_out inner join book_out using(no_book_out) where d_book_out.part_no = kd and book_out.customer = cust and book_out.no_po = po;
     declare continue handler for not found set kosong=true;
     open cur;
     fetch cur into bo;
     close cur;

     if kosong=true then
        return(0);
        else
            if bo >= 1 then
            return(bo);
            else
            return(0);
            end if;
     end if;
end;

#
# Definition for the `func_qty_book_out_delete` function : 
#

DROP FUNCTION IF EXISTS `func_qty_book_out_delete`;

CREATE FUNCTION `func_qty_book_out_delete`(noo VARCHAR(12), pn VARCHAR(10))
    RETURNS int(10)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare bo integer(10);
     declare cur cursor for select qty_book_out from d_book_out where no_book_out = noo and part_no = pn;
     declare continue handler for not found set kosong=true;
     open cur;
     fetch cur into bo;
     close cur;

     if kosong=true then
        return(0);
        else
            return(bo);
     end if;
end;

#
# Definition for the `func_qty_return` function : 
#

DROP FUNCTION IF EXISTS `func_qty_return`;

CREATE FUNCTION `func_qty_return`(kd VARCHAR(10), cust VARCHAR(100), po VARCHAR(12))
    RETURNS tinyint(4)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare rt integer(10);
     declare cur cursor for select sum(qty_return_parts) from d_return_parts inner join return_parts using(no_return_parts) where d_return_parts.part_no = kd and return_parts.customer = cust and return_parts.no_po = po;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into rt;
     close cur;

     if kosong=true then
        return(0);
        else
            if rt >= 1 then
            return(rt);
            else
            return(0);
            end if;
     end if;
end;

#
# Definition for the `func_qty_return_delete` function : 
#

DROP FUNCTION IF EXISTS `func_qty_return_delete`;

CREATE FUNCTION `func_qty_return_delete`(nor VARCHAR(12), pn VARCHAR(10))
    RETURNS int(10)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare br integer(10);
     declare cur cursor for select qty_return_parts from d_return_parts where no_return_parts = nor and part_no = pn;
     declare continue handler for not found set kosong=true;
     open cur;
     fetch cur into br;
     close cur;

     if kosong=true then
        return(0);
        else
            return(br);
     end if;
end;

#
# Definition for the `func_res_pn` function : 
#

DROP FUNCTION IF EXISTS `func_res_pn`;

CREATE FUNCTION `func_res_pn`(kd VARCHAR(10))
    RETURNS varchar(15)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare res varchar(15);
     declare cur cursor for select res_pn from parts where part_no=kd;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into res;
     close cur;

     if kosong=true then
        return('Parts Unknown');
        else
            return(res);
     end if;
end;

#
# Definition for the `func_search_update_book_in` function : 
#

DROP FUNCTION IF EXISTS `func_search_update_book_in`;

CREATE FUNCTION `func_search_update_book_in`(kd VARCHAR(10), ni CHAR(12))
    RETURNS varchar(10)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare av varchar(10);
     declare cur cursor for select part_no from d_book_in where part_no=kd and no_book_in = ni;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into av;
     close cur;

     if kosong=true then
        return('0');
        else
            return('1');
     end if;
end;

#
# Definition for the `func_search_update_book_out` function : 
#

DROP FUNCTION IF EXISTS `func_search_update_book_out`;

CREATE FUNCTION `func_search_update_book_out`(kd VARCHAR(10), ni CHAR(12))
    RETURNS varchar(10)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare av varchar(10);
     declare cur cursor for select part_no from d_book_out where part_no=kd and no_book_out = ni;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into av;
     close cur;

     if kosong=true then
        return('0');
        else 
            return('1');
     end if;
end;

#
# Definition for the `func_stock` function : 
#

DROP FUNCTION IF EXISTS `func_stock`;

CREATE FUNCTION `func_stock`(kd VARCHAR(10))
    RETURNS int(10)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare st integer(10);
     declare cur cursor for select stock from parts where part_no=kd;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into st;
     close cur;

     if kosong=true then
        return(0);
        else
            return(st);
     end if;
end;

#
# Definition for the `func_type` function : 
#

DROP FUNCTION IF EXISTS `func_type`;

CREATE FUNCTION `func_type`(kd VARCHAR(10))
    RETURNS varchar(20)
    NOT DETERMINISTIC
    CONTAINS SQL
    SQL SECURITY DEFINER
    COMMENT ''
begin
     declare kosong boolean;
     declare typ varchar(100);
     declare cur cursor for select type from parts where part_no=kd;
     declare continue handler for not found set kosong=true;

     open cur;
     fetch cur into typ;
     close cur;

     if kosong=true then
        return('Parts Unknown');
        else
            return(typ);
     end if;
end;

