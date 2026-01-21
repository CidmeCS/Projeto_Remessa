CREATE OR REPLACE FUNCTION fc_MinhaFuncao(processo integer)
RETURNS void AS $$
BEGIN
    IF processo = 0 THEN
        -- Processo 0
        RAISE NOTICE 'Executando processo 0';
		
		ALTER SEQUENCE tbl_contrato_id_contrato_int_seq RESTART WITH 1000;
		ALTER SEQUENCE tbl_parcela_id_parcela_int_seq 	RESTART WITH 1000;
		ALTER SEQUENCE tbl_cliente_id_cliente_int_seq 	RESTART WITH 1000;
		ALTER SEQUENCE tbl_contato_id_contato_int_seq 	RESTART WITH 1000;
		ALTER SEQUENCE tbl_email_id_email_int_seq 		RESTART WITH 1000;
		ALTER SEQUENCE tbl_endereco_id_endereco_int_seq RESTART WITH 1000;

        
		DROP TABLE IF EXISTS tbl_importacao_contrato; -- select * from tbl_importacao_contrato -- select * from tbl_importacao
		create table tbl_importacao_contrato as 
		Select distinct on (t.contrato)
			case when c.id_contrato_int is null then nextval('tbl_contrato_id_contrato_int_seq'::regclass) else c.id_contrato_int end as id_contrato_int,
			case when c.id_contrato_int is null then 'I' else 'A' end as incluir_alterar_str,
			t.cpf as cpf_str,
			t.contrato as contrato_str,
			t.nome_cliente as nome_cliente_str,
			t.nascimento as nascimento_dat
		from tbl_importacao t
		left join tbl_contrato c on c.cpf_str = t.cpf;

		DROP TABLE IF EXISTS tbl_importacao_parcela; -- select * from tbl_importacao_parcela
		create table tbl_importacao_parcela as 
		Select distinct on (id_contrato_int, id_parcela_int)
			case when p.id_parcela_int is null then nextval('tbl_parcela_id_parcela_int_seq'::regclass) else p.id_parcela_int end as id_parcela_int,
			case when p.id_parcela_int is null then 'I' else 'A' end as incluir_alterar_str,
			tc.id_contrato_int,
			t.parcela as parcela_int,
			t.vencimento as vencimento_dat,
			t.valor as valor_num
		from tbl_importacao t
		join tbl_importacao_contrato tc on tc.contrato_str = t.contrato
		left join tbl_parcela p on p.id_contrato_int = tc.id_contrato_int;
		
		DROP TABLE IF EXISTS tbl_importacao_cliente; -- select * from tbl_importacao_cliente
		create table tbl_importacao_cliente as 
		Select distinct on (t.cpf)
			case when cli.id_cliente_int is null then nextval('tbl_cliente_id_cliente_int_seq'::regclass) else cli.id_cliente_int end as id_cliente_int,
			case when cli.id_cliente_int is null then 'I' else 'A' end as incluir_alterar_str,
			t.cpf as cpf_str,
			t.nome_cliente as nome_cliente_str,
			t.nascimento as nascimento_dat
		from tbl_importacao t
		join tbl_importacao_contrato tc on tc.contrato_str = t.contrato
		left join tbl_cliente cli on cli.cpf_str = t.cpf;

				
		DROP TABLE IF EXISTS tbl_importacao_contato; -- select * from tbl_importacao_contato
		CREATE TABLE tbl_importacao_contato AS
		
		SELECT distinct on (id_cliente_int,contato_str)
			CASE 
				WHEN ctt.id_contato_int IS NULL 
				THEN nextval('tbl_contato_id_contato_int_seq'::regclass) 
				ELSE ctt.id_contato_int 
			END AS id_contato_int,
			CASE 
				WHEN ctt.id_contato_int IS NULL 
				THEN 'I' ELSE 'A' 
			END AS incluir_alterar_str,
			tcli.id_cliente_int,
			t.telefone AS contato_str,
			3 as id_tipocontato_int
		FROM tbl_importacao t
		JOIN tbl_importacao_cliente tcli ON tcli.cpf_str = t.cpf
		LEFT JOIN tbl_contato ctt ON ctt.contato_str = t.telefone

		UNION

		SELECT distinct on (id_cliente_int,contato_str)
			CASE 
				WHEN ctt.id_contato_int IS NULL 
				THEN nextval('tbl_contato_id_contato_int_seq'::regclass) 
				ELSE ctt.id_contato_int 
			END AS id_contato_int,
			CASE 
				WHEN ctt.id_contato_int IS NULL 
				THEN 'I' ELSE 'A' 
			END AS incluir_alterar_str,
			tcli.id_cliente_int,
			t.celular AS contato_str,
			2 as id_tipocontato_int
		FROM tbl_importacao t
		JOIN tbl_importacao_cliente tcli ON tcli.cpf_str = t.cpf
		LEFT JOIN tbl_contato ctt ON ctt.contato_str = t.celular;
		
		DROP TABLE IF EXISTS tbl_importacao_email; -- select * from tbl_importacao_email
		CREATE TABLE tbl_importacao_email AS
		SELECT distinct on (id_cliente_int,email_str)
			CASE 
				WHEN ctt.id_email_int IS NULL 
				THEN nextval('tbl_email_id_email_int_seq'::regclass) 
				ELSE ctt.id_email_int 
			END AS id_email_int,
			CASE 
				WHEN ctt.id_email_int IS NULL 
				THEN 'I' ELSE 'A' 
			END AS incluir_alterar_str,
			tcli.id_cliente_int,
			t.email AS email_str,
			1 as id_tipocontato_int
		FROM tbl_importacao t
		JOIN tbl_importacao_cliente tcli ON tcli.cpf_str = t.cpf
		LEFT JOIN tbl_email ctt ON ctt.email_str = t.email;

		DROP TABLE IF EXISTS tbl_importacao_endereco; -- select * from tbl_importacao_endereco
		CREATE TABLE tbl_importacao_endereco AS
		SELECT distinct on (id_cliente_int,logradouro_str, bairro_str, cidade_str, uf_str )
			CASE 
				WHEN ctt.logradouro_str IS NULL  
				THEN nextval('tbl_endereco_id_endereco_int_seq'::regclass) 
				ELSE ctt.id_endereco_int 
			END AS id_endereco_int,
			CASE 
				WHEN ctt.id_endereco_int IS NULL 
				THEN 'I' ELSE 'A' 
			END AS incluir_alterar_str,
			tcli.id_cliente_int,
			
			t.logradouro AS logradouro_str,
			t.bairro AS bairro_str,
			t.cidade AS cidade_str,
			t.uf AS uf_str,
			
			4 as id_tipocontato_int
		FROM tbl_importacao t
		JOIN tbl_importacao_cliente tcli ON tcli.cpf_str = t.cpf
		LEFT JOIN tbl_endereco ctt ON (ctt.logradouro_str = t.logradouro and ctt.bairro_str = t.bairro and ctt.cidade_str = t.cidade and ctt.uf_str = t.uf )
		where (t.logradouro is not null and t.bairro is not null and t.cidade is not null and t.uf is not null);


    


    ELSIF processo = 1 THEN
        -- Processo 1
        RAISE NOTICE 'Executando processo 1';
        
		update tbl_importacao set inconsistencia = 'O valor da parcela está zerado' where valor = '0';
		delete from tbl_importacao_parcela where valor_num  <= '0';
		
		--select * from tbl_importacao_parcela;
		--select * from tbl_importacao;

    ELSIF processo = 2 THEN
        -- Processo 2
        RAISE NOTICE 'Executando processo 2'; 
        
		insert into tbl_contrato (id_contrato_int, contrato_str, cpf_str, nome_cliente_str, nascimento_dat)
		select id_contrato_int, contrato_str, cpf_str, nome_cliente_str, nascimento_dat
		from tbl_importacao_contrato
		where incluir_alterar_str = 'I';
		
		-- select * from tbl_contrato;
		-- truncate table tbl_contrato;

    ELSIF processo = 3 THEN
        -- Processo 3
        RAISE NOTICE 'Executando processo 3';
       
	   UPDATE tbl_contrato c
		SET contrato_str      = i.contrato_str,
			cpf_str           = i.cpf_str,
			nome_cliente_str  = i.nome_cliente_str,
			nascimento_dat    = i.nascimento_dat
		FROM tbl_importacao_contrato i
		WHERE c.id_contrato_int = i.id_contrato_int
		  AND i.incluir_alterar_str = 'A';
		  

    ELSIF processo = 4 THEN
        -- Processo 4
        RAISE NOTICE 'Executando processo 4';
        insert into tbl_parcela (id_parcela_int, id_contrato_int, parcela_int, vencimento_dat, valor_num)
		select id_parcela_int, id_contrato_int, parcela_int, vencimento_dat, valor_num
		from tbl_importacao_parcela
		where incluir_alterar_str = 'I';
		
		

    ELSIF processo = 5 THEN
        -- Processo 5
        RAISE NOTICE 'Executando processo 5';
        UPDATE tbl_parcela p
		SET parcela_int    = i.parcela_int,
			vencimento_dat = i.vencimento_dat,
			valor_num      = i.valor_num
		FROM tbl_importacao_parcela i
		WHERE p.id_parcela_int = i.id_parcela_int
		  AND i.incluir_alterar_str = 'A';
			
		--select * from tbl_importacao_parcela
		--select * from tbl_parcela
		--truncate tbl_parcela;

    ELSIF processo = 6 THEN
        -- Processo 6
        RAISE NOTICE 'Executando processo 6';
        
		insert into tbl_cliente (id_cliente_int, cpf_str, nome_cliente_str, nascimento_dat)
		select id_cliente_int, cpf_str, nome_cliente_str, nascimento_dat
		from tbl_importacao_cliente
		where incluir_alterar_str = 'I';

    ELSIF processo = 7 THEN
        -- Processo 7
        RAISE NOTICE 'Executando processo 7';
        
		UPDATE tbl_cliente c
		SET cpf_str          = i.cpf_str,
			nome_cliente_str = i.nome_cliente_str,
			nascimento_dat   = i.nascimento_dat
		FROM tbl_importacao_cliente i
		WHERE c.id_cliente_int = i.id_cliente_int
		  AND i.incluir_alterar_str = 'A';
		  
		  --select * from tbl_cliente

	ELSIF processo = 8 THEN
        -- Processo 8
        RAISE NOTICE 'Executando processo 8';
        
		insert into tbl_contato (id_contato_int, id_cliente_int, id_tipocontato_int, contato_str)
		select id_contato_int, id_cliente_int, id_tipocontato_int, contato_str
		from tbl_importacao_contato
		where incluir_alterar_str = 'I';

    ELSIF processo = 9 THEN
        -- Processo 9
        RAISE NOTICE 'Executando processo 9';
        
		UPDATE tbl_contato c
		SET id_cliente_int     = i.id_cliente_int,
			id_tipocontato_int = i.id_tipocontato_int,
			contato_str        = i.contato_str
		FROM tbl_importacao_contato i
		WHERE c.id_contato_int = i.id_contato_int
		  AND i.incluir_alterar_str = 'A';

		  
		  --select * from tbl_contato

	ELSIF processo = 10 THEN
        -- Processo 10
        RAISE NOTICE 'Executando processo 10';
        
		insert into tbl_email (id_email_int, id_cliente_int, id_tipocontato_int, email_str)
		select id_email_int, id_cliente_int, id_tipocontato_int, email_str
		from tbl_importacao_email
		where incluir_alterar_str = 'I';

    ELSIF processo = 11 THEN
        -- Processo 11
        RAISE NOTICE 'Executando processo 11';
        
		UPDATE tbl_email e
		SET id_cliente_int     = i.id_cliente_int,
			id_tipocontato_int = i.id_tipocontato_int,
			email_str          = i.email_str
		FROM tbl_importacao_email i
		WHERE e.id_email_int = i.id_email_int
		  AND i.incluir_alterar_str = 'A';


		  
		  --select * from tbl_email

	ELSIF processo = 12 THEN
        -- Processo 12
        RAISE NOTICE 'Executando processo 13';
        
		insert into tbl_endereco (id_endereco_int, id_cliente_int, id_tipocontato_int, logradouro_str, bairro_str, cidade_str, uf_str)
		select id_endereco_int, id_cliente_int, id_tipocontato_int, logradouro_str, bairro_str, cidade_str, uf_str
		from tbl_importacao_endereco
		where incluir_alterar_str = 'I';

    ELSIF processo = 13 THEN
        -- Processo 13
        RAISE NOTICE 'Executando processo 13';
        
		UPDATE tbl_endereco e
		SET id_cliente_int     = i.id_cliente_int,
			id_tipocontato_int = i.id_tipocontato_int,
			logradouro_str     = i.logradouro_str,
			bairro_str         = i.bairro_str,
			cidade_str         = i.cidade_str,
			uf_str             = i.uf_str
		FROM tbl_importacao_endereco i
		WHERE e.id_endereco_int = i.id_endereco_int
		  AND i.incluir_alterar_str = 'A';

		  
		  --select * from tbl_endereco.


    ELSE
        RAISE NOTICE 'Processo não reconhecido: %', processo;
    END IF;
END;
$$ LANGUAGE plpgsql;

select fc_MinhaFuncao(0);
select fc_MinhaFuncao(1);
select fc_MinhaFuncao(2);
select fc_MinhaFuncao(3);
select fc_MinhaFuncao(4);
select fc_MinhaFuncao(5);
select fc_MinhaFuncao(6);
select fc_MinhaFuncao(7);
select fc_MinhaFuncao(8);
select fc_MinhaFuncao(9);
select fc_MinhaFuncao(10);
select fc_MinhaFuncao(11);
select fc_MinhaFuncao(12);
select fc_MinhaFuncao(13);